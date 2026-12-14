// Aplikasi web interaktif desain bangunan. Semua angka dibaca dari mesin rumus Excel (engine.js).
(function () {
  'use strict';
  const D = 'DASHBOARD', G = '90_BANTU_GAMBAR';
  if (window.WBP) Object.assign(window.WB, window.WBP); // Excel pelengkap ujian: ringkasan dan keruntuhan bendungan (lembar diberi awalan P)
  if (window.WBR) Object.assign(window.WB, window.WBR); // Excel revisi (floodway baru, bendungan pelimpah + lubang air baku, dinding mangrove, reduksi, peringkat) digabung dengan Excel desain
  const book = new XL.Book(window.WB);
  const $ = (id) => document.getElementById(id);
  // baris kartu DASHBOARD dicari dari judulnya, supaya tetap benar bila Excel menambah baris
  const tipe = (b) => b.tipe || b.jenis;
  let S25 = '25_BENDUNGAN_50M'; // lembar bendungan urugan bangunan aktif (25: P1 dan Battang, 26: Latuppa)
  // baris debit 01_DATA dicari dari kode di kolom A, dan awal hidrograf dari kepala 't (jam)', supaya tetap benar bila Excel menyisipkan bangunan (mis. Bd)
  const barisKode = (k) => { const g = window.WB['01_DATA']; for (let r = 0; r < g.length; r++) if (String(book.get('01_DATA', r, 0)).trim() === k) return r + 1; return 0; };
  for (const b of window.BANGUNAN) if (b.qKode) b.qRow = barisKode(b.qKode);
  const HID0 = barisKode('t (jam)'); // baris kepala (1 basis) = baris data pertama (0 basis)
  (function aturKartu() {
    const g = window.WB[D]; const no = { bendung: 1, sabo: 2, checkdam: 3, bendungan: 4, bendunganKering: 5, bendungGerak: 6, kolam: 7, floodway: 8, tanggul: 9, bendunganUrugan: 10 };
    const B = (i) => (g[i] && typeof g[i][1] === 'string' ? g[i][1] : '');
    for (const j in no) {
      const i0 = g.findIndex((r, i) => new RegExp('^' + no[j] + '\\. ').test(B(i)) && B(i + 1) === 'Bangunan yang ditampilkan'); if (i0 < 0) continue;
      let sel = null, uk = null, ang = null, sta = null;
      for (let i = i0 + 1; i < i0 + 30 && i < g.length; i++) {
        const t = B(i); if (/^\d+\. /.test(t)) break;
        if (t === 'Bangunan yang ditampilkan') sel = i + 1; else if (t === 'Ukuran yang bisa diubah') uk = i + 1; else if (/^Angka utama/.test(t)) ang = i + 1; else if (/^Status cek/.test(t)) { sta = i + 1; break; }
      }
      const k = KARTU[j]; if (!uk || !ang || !sta) continue;
      if (k.sel !== null) k.sel = sel; const u = []; for (let r = uk + 1; r < ang; r++) u.push(r); k.ukuran = u; k.angka = [ang + 1, sta - 1]; k.status = sta;
    }
    // floodway: teks pilihan, nama dan awalan cek dibaca dari daftar pilihan kartu DASHBOARD (kolom AA dst.), supaya tetap cocok bila nama tipe di Excel berubah
    const kf = KARTU.floodway; const opsi = kf.sel ? (g[kf.sel - 1] || []).slice(26).filter((v) => typeof v === 'string' && v) : [];
    for (const b of BANGUNAN) if (b.pilihKe && opsi[b.pilihKe - 1]) { const t = opsi[b.pilihKe - 1]; b.pilih = t; b.nama = 'Floodway ' + t.replace(/^Pipa/, 'pipa'); b.cek = [b.cek[0], ['Floodway ' + t + ':'].concat(b.cekLain || [])]; }
  })();
  // ---------- bahasa (Indonesia / English) ----------
  let LANG = 'id'; try { LANG = localStorage.getItem('bahasa') || 'id'; } catch (e) { /* berkas lokal */ }
  const KAMUS = () => window.KAMUS_EN || {};
  function tanpaKode(t) { // nama 'Bendungan Battang H 52 m' tanpa kode titik 182.021 (teks Excel desain dan terjemahan lama)
    return t.replace(/Bendungan Battang 182\.021(?!\d)/g, 'Bendungan Battang').replace(/Battang [Dd]am 182\.021(?!\d)/g, 'Battang Dam').replace(/\b(Bendungan|[Bb]endungan urugan|urugan|Urugan) Battang 182\.021(?!\d)/g, '$1 Battang').replace(/\b(dam|Dam) 182\.021(?!\d)/g, 'Battang $1')
      .replace(/Bendungan 182\.021(?!\d)/g, 'Bendungan Battang').replace(/Battang 182\.021(?!\d)/g, 'Bendungan Battang').replace(/182\.021(?!\d)/g, LANG === 'en' ? 'Battang Dam' : 'Bendungan Battang'); }
  let idAktif = null; // bangunan yang sedang dibuka (dipakai T untuk istilah bendung H 10 m)
  function namaH10(t) { // Latuppa H 10 m disebut bendung pengendali banjir (desain tetap)
    if (!/H ?10\b/.test(t)) return t;
    return t.replace(/\bBendungan (?:beton )?Latuppa (181\.232 )?H ?10(?: m)?(?![\d,.]?\d)/g, (m, k) => 'Bendung pengendali banjir Latuppa ' + (k || '') + 'H 10 m').replace(/\bBendungan L H10\b/g, 'Bendung pengendali banjir Latuppa H 10 m').replace(/\b([Bb])endungan (H ?10)\b/g, '$1endung pengendali banjir $2')
      .replace(/\bLatuppa (?:[Cc]oncrete )?[Dd]am,? (181\.232 )?H ?10(?: m)?(?![\d,.]?\d)/g, (m, k) => 'Latuppa flood control weir ' + (k || '') + 'H 10 m').replace(/\bH10 dam\b/g, 'H10 flood control weir').replace(/\b[Dd]am H10\b/g, 'flood control weir H10'); }
  function kataBendung(t) { // di halaman H 10 m: tubuh/puncak/keruntuhan bendungan -> bendung
    return t.replace(/Bendungan dan pelimpah/g, 'Bendung dan pelimpah').replace(/\bbendungan 10 m\b/g, 'bendung 10 m').replace(/\b(tubuh|puncak|[Tt]inggi|[Kk]eruntuhan|kaki|as|hilir|hulu|fondasi) bendungan\b(?!\s+(?:L21|P1|urugan|Battang|Latuppa))/g, '$1 bendung')
      .replace(/\b([Dd])am (body|crest|height|break|toe|axis|foundation|and spillway)\b/g, (m, d, w) => (d === 'D' ? 'Weir ' : 'weir ') + w).replace(/\bthe dam\b(?!\s+(?:L21|P1))/g, 'the weir'); }
  function T(s) { let r = T0(s); if (typeof r !== 'string') return r; if (r.indexOf('182.021') >= 0) r = tanpaKode(r); r = namaH10(r); try { if (S25 !== '25_BENDUNGAN_50M') r = r.replace(/\b(lembar|sheet) 25\b/g, '$1 26'); } catch (e) {} return idAktif === 'BDL10' ? kataBendung(r) : r; }
  function T0(s) { if (LANG !== 'en' || s == null) return s; const k = KAMUS(); const t = String(s).trim(); if (k[t] !== undefined) return k[t]; for (const [re, r] of (window.POLA_EN || [])) if (re.test(t)) return t.replace(re, r); return s; }
  const TF = (k, ...a) => String(T(k)).replace(/\{(\d)\}/g, (_, i) => a[+i]);
  const esc = (t) => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;');

  // ---------- format angka gaya Indonesia ----------
  function fmt(v, d) {
    if (typeof v !== 'number' || !isFinite(v)) return String(v == null ? '' : v);
    if (d === undefined) d = Math.abs(v) >= 1000 ? 0 : Math.abs(v) >= 100 ? 1 : 2;
    if (LANG === 'en') return v.toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d });
    return XL.fmtNum(v, d, true);
  }
  const num = (v) => (typeof v === 'number' && isFinite(v) ? v : NaN);

  // ---------- keadaan ----------
  const st = {
    b: null,            // bangunan aktif
    selisih: {},        // id -> {baris: indeks pilihan}
    tepi: {},           // id -> geser tinggi tepi (m)
    kala: {},           // id -> kunci kala ulang
    u17: {},            // masukan lembar 17 yang diubah pengguna (alamat -> nilai)
    kondisi: {},        // id -> 'penuh' atau 'baru' (sel kondisi endapan di Excel)
    t: 0, main: false, laju: 1, arah: 1, tTuju: null,
    geo: null, ser: null
  };

  // ---------- akses Excel ----------
  function pasang(b) {
    // mulai dari desain resmi, lalu pasang pilihan bangunan ini
    book.reset();
    const k = KARTU[tipe(b)];
    if (k.sel) book.setA(D, 'C' + k.sel, b.pilih);
    for (const a in st.u17) book.setA(S17, a, st.u17[a]);
    const kd = SEL_KONDISI[b.jenis]; if (kd && st.kondisi[b.id]) book.setA(kd[0], kd[1], st.kondisi[b.id]);
    { const g2 = window.WB['02_BENDUNG'], f393 = g2 && g2[392] && g2[392][7]; if (f393 === '=$H$338+$H$307') book.setA('02_BENDUNG', 'H393', '=$H$338+$H$307-$H$8'); } // Bd: tinggi puncak tanggul di atas dasar = elevasi puncak (z_bt + h_t) − dasar sungai z0, bukan elevasi
    pasangJaring(b);
    pasangBishop(b);
    pasangFem(b);
    pasangKolamR(b);
    const s = st.selisih[b.id] || {};
    for (const r of k.ukuran) {
      const daftar = daftarSelisih(r);
      const i = s[r];
      if (i !== undefined && daftar[i] !== undefined) book.setA(D, 'E' + r, daftar[i]);
    }
    pasangRevisi(b);
  }
  function daftarSelisih(r) {
    const row = window.WB[D][r - 1] || []; const out = [];
    for (let c = 26; c < row.length; c++) if (row[c] !== null && row[c] !== undefined && row[c] !== '') out.push(String(row[c]));
    return out;
  }
  function indeksNol(r) { const d = daftarSelisih(r); const i = d.findIndex((x) => Math.abs(parseFloat(x)) < 1e-9); return i < 0 ? 0 : i; }

  // ---------- garis gambar dari 90_BANTU_GAMBAR ----------
  function bacaGeo(b, judul) {
    const k = KARTU[tipe(b)]; const g = window.WB[G]; const it = g.findIndex((r) => r && typeof r[0] === 'string' && r[0].startsWith(judul || (k.lembar + ':'))); if (judul && it < 0) return null; const r0 = it >= 0 ? it + 1 : k.blok - 1;
    const lines = {}; const ekstra = {}; const putus = {};
    for (let r = r0 + 1; r < r0 + 60 && r < g.length; r++) {
      const a = g[r] && g[r][0]; if (r > r0 + 1 && typeof a === 'string' && a.length > 20 && /^\d\d_/.test(a)) break;
      const m = typeof a === 'string' && /^([a-z][A-Za-z0-9]*) ([xz])$/.exec(a);
      if (m) {
        const arr = [];
        for (let c = 1; c < 80; c++) { const v = book.get(G, r, c); if (typeof v !== "number") break; arr.push(v); }
        lines[m[1]] = lines[m[1]] || {}; lines[m[1]][m[2]] = arr;
      }
      if (a === 'x') {
        for (let c = 1; c < 30; c++) { const nm = book.get(G, r, c); const v = book.get(G, r + 1, c); if (typeof nm === 'string' && nm) ekstra[nm] = v;
          // garis putus tanah eksisting (median DEM) dari tabel grafik panel: titik x yang punya nilai
          if (typeof nm === 'string' && /^tanah eksisting/.test(nm)) { const P = []; for (let rr = r + 1; rr < r + 400 && rr < g.length; rr++) { const xv = book.get(G, rr, 0), zv = book.get(G, rr, c); if (typeof xv !== 'number') break; if (typeof zv === 'number') P.push([xv, zv]); } if (P.length > 1) putus[nm] = P; }
          // batas lapis beton K-300 (FEM 23), puncak tebing eksisting kiri/kanan (DEM) dan puncak tanggul ruas: NA di luar ruas (dipisah jadi beberapa ruas dengan null)
          if (typeof nm === 'string' && /^(batas lapis beton|puncak tebing|puncak tanggul \()/.test(nm)) { const P = []; for (let rr = r + 1; rr < r + 400 && rr < g.length; rr++) { const xv = book.get(G, rr, 0), zv = book.get(G, rr, c); if (typeof xv !== 'number') break; if (typeof zv === 'number') P.push([xv, zv]); else if (P.length && P[P.length - 1]) P.push(null); } while (P.length && !P[P.length - 1]) P.pop(); if (P.filter(Boolean).length > 1) putus[nm] = P; } }
        break;
      }
    }
    // blok ukuran untuk gambar (baris 'ukr': label, x1, z1, x2, z2, nilai, satuan, arah) sesudah garis panel
    const ukr = [];
    for (let r = r0 + 1; r < r0 + 120 && r < g.length; r++) {
      const a = g[r] && g[r][0]; if (typeof a === 'string' && a.length > 20 && /^\d\d_/.test(a)) break;
      if (a === 'ukr') { const v = (c) => book.get(G, r, c); const u = { lab: String(v(1)), x1: num(v(2)), z1: num(v(3)), x2: num(v(4)), z2: num(v(5)), n: num(v(6)), sat: v(7) == null || XL.isErr(v(7)) ? '' : String(v(7)), arah: String(v(8)) }; if (isFinite(u.x1) && isFinite(u.z1)) ukr.push(u); }
    }
    const out = {};
    for (const key in lines) { const L = lines[key]; out[key] = L.x.map((x, i) => [x, L.z[i]]); }
    // garis tanah diperpanjang sampai ujung gambar bila lebih pendek dari garis lain
    if (out.g) { let xm = -1e9; for (const k in out) for (const p of out[k]) xm = Math.max(xm, p[0]); const n = out.g.length; if (out.g[n - 1][0] < xm - 1e-6) out.g.push([xm, out.g[n - 1][1]]); }
    return { L: out, ekstra, ukr, putus };
  }
  // nilai z garis pada x; sisi 'l' atau 'r' untuk lompatan tegak
  function zAt(line, x, side) {
    if (!line || !line.length) return null;
    if (x <= line[0][0]) return line[0][1];
    const n = line.length;
    if (x >= line[n - 1][0]) return line[n - 1][1];
    if (x === x) { // garis urut naik: cari biner (hasil sama dengan pencarian berurutan di bawah)
      if (line._urut !== n) { let u = true; for (let i = 1; i < n && u; i++) u = line[i][0] >= line[i - 1][0]; line._urut = u ? n : -n; }
      if (line._urut === n) {
        if (side === 'r') { let lo = 0, hi = n - 1; while (lo < hi) { const m = (lo + hi + 1) >> 1; if (line[m][0] <= x) lo = m; else hi = m - 1; }
          const p0 = line[lo], p1 = line[lo + 1]; return x === p0[0] ? p0[1] : p0[1] + (p1[1] - p0[1]) * (x - p0[0]) / (p1[0] - p0[0]); }
        let lo = 1, hi = n - 1; while (lo < hi) { const m = (lo + hi) >> 1; if (line[m][0] >= x) hi = m; else lo = m + 1; }
        const p0 = line[lo - 1], p1 = line[lo]; return p0[1] + (p1[1] - p0[1]) * (x - p0[0]) / (p1[0] - p0[0]);
      }
    }
    if (side === 'r') {
      for (let i = n - 1; i > 0; i--) { const [x0, z0] = line[i - 1], [x1, z1] = line[i]; if (x >= x0 && x <= x1) { if (x === x0) { let j = i - 1; while (j + 1 < n && line[j + 1][0] === x) j++; return line[j][1]; } return x1 === x0 ? z1 : z0 + (z1 - z0) * (x - x0) / (x1 - x0); } }
    }
    for (let i = 1; i < n; i++) { const [x0, z0] = line[i - 1], [x1, z1] = line[i]; if (x >= x0 && x <= x1) return x1 === x0 ? z0 : z0 + (z1 - z0) * (x - x0) / (x1 - x0); }
    return line[n - 1][1];
  }

  // ---------- hidrograf dan debit ----------
  function hidrografBentuk(kol) {
    const v = []; for (let r = HID0; r < HID0 + 145; r++) v.push(num(book.get('01_DATA', r, kol)) || 0);
    const mx = Math.max(...v) || 1; return v.map((x) => x / mx);
  }
  function debitKala(b, kk) {
    const K = KALA.find((x) => x.k === kk); return num(book.get('01_DATA', b.qRow - 1, K.kol));
  }
  // Excel revisi DATA_PENELUSURAN: bendungan L21, P1, B021; Q2 sampai QPMF; tiap 5 menit selama 12 jam (diambil tiap 10 menit, sesudah 12 jam ditahan pada nilai terakhir)
  const SR = 'DATA_PENELUSURAN'; let indeksSR = null;
  function seriRevisi(kode, kk) {
    const g = window.WB[SR]; if (!g) return null;
    if (!indeksSR) { indeksSR = {}; for (let r = 1; r < g.length; r++) { const k = g[r][0] + '|' + g[r][1]; (indeksSR[k] = indeksSR[k] || []).push(r); } }
    const rows = indeksSR[kode + '|' + (kk === 'PMF' ? 'QPMF' : kk)]; if (!rows) return null;
    const I = [], H = [], O = [], Os = [], Ol = [];
    for (let k = 0; k <= 144; k++) { const r = rows[Math.min(rows.length - 1, k * 2)]; const v = (c) => num(book.get(SR, r, c)) || 0; I.push(k * 2 < rows.length ? v(3) : 0); H.push(v(5)); O.push(v(8)); Os.push(v(6)); Ol.push(v(7)); }
    let Ipk = 0; for (const r of rows) Ipk = Math.max(Ipk, num(book.get(SR, r, 3)) || 0); // puncak dari semua baris 5 menit (sama dengan angka Excel 03)
    return { I, H, O, Os, Ol, Ipk };
  }
  // outlet kolam mengikuti Excel revisi 06 langkah 6G (mercu tetap tanpa celah dasar): Kolam 1 lebar celah 08 C10, Kolam 2 kolom 20_CFD_KONTROL 'Kolam 2 outlet pipa' jadi mercu tetap c, L
  function q6G(judul, kk) { const S6 = '06_REDUKSI_BANGUNAN', g = window.WB[S6] || []; const i0 = g.findIndex((x) => x && /^LANGKAH 6G/.test(String(x[0] || ''))); if (i0 < 0) return NaN; // Q masuk kala kk dari tabel hasil di bawah judul (06 langkah 6G)
    let j = -1; for (let r = i0; r < g.length; r++) if (g[r] && judul.test(String(g[r][0] || ''))) { j = r; break; } if (j < 0) return NaN;
    for (let r = j + 1; r < Math.min(g.length, j + 30); r++) if (g[r] && String(g[r][0] || '') === kk) return num(book.get(S6, r, 1)); return NaN; }
  function nilai6G(re) { const S6 = '06_REDUKSI_BANGUNAN', g = window.WB[S6] || []; const i0 = g.findIndex((x) => x && /^LANGKAH 6G/.test(String(x[0] || ''))); if (i0 < 0) return NaN; for (let r = i0; r < g.length; r++) if (g[r] && re.test(String(g[r][0] || ''))) return num(book.get(S6, r, 2)); return NaN; }
  function pasangKolamR(b) {
    if (!b.seriRK || !kalaKolamR(b).length) return;
    if (b.seriRK === 'K1') { const bc = nilai6G(/^Lebar celah dasar desain (baru|akhir)/); if (isFinite(bc)) book.setA('08_KOLAM', 'C10', bc);
      const dzt = nilai6G(/^Peninggian tanggul utama/), f0 = book.rawAsli('08_KOLAM', 12, 2); // Excel revisi 06 langkah 6G: tanggul Kolam 1 dinaikkan Δz_tu, h_p desain + Δz_tu (rumus asli tetap jalan)
      if (isFinite(dzt) && dzt > 0 && typeof f0 === 'string' && f0[0] === '=') book.setA('08_KOLAM', 'C13', '=(' + f0.slice(1) + ')+' + dzt);
      // lembar 18 Kolam 1 tanpa celah, mulai penuh di mercu (sama dengan salinan hitung ulang gambar kerja kolam, ubah18.py): Q25/Q100 dari tabel hasil 6G,
      // muka normal = mercu, ruas pelimpah darurat menerima sisa di atas mercu, koperan 3,5 m (gradien keluar tanpa celah 0,262 ke 0,245)
      const q25 = q6G(/^Hasil penelusuran Kolam 1/, 'Q25'), q100 = q6G(/^Hasil penelusuran Kolam 1/, 'Q100');
      if (isFinite(q25) && isFinite(q100)) { const S18 = '18_DETAIL_KOLAM'; book.setA(S18, 'C13', q25); book.setA(S18, 'C14', q100); book.setA(S18, 'C53', '=$C$8');
        book.setA(S18, 'C26', '=1.7*$C$12*MAX($C$22-$C$11,0)^1.5'); book.setA(S18, 'C25', '=MAX(0,$C$14-$C$24-$C$26)'); book.setA(S18, 'C56', 3.5); } }
    if (b.seriRK === 'K2') { const c = nilai6G(/^Mercu pelimpah samping masuk = mercu tetap keluar/), L = nilai6G(/^Panjang pelimpah samping dan mercu keluar/), h = window.WB['20_CFD_KONTROL'][28] || [], k = h.indexOf('Kolam 2 outlet pipa');
      const q25 = q6G(/^Kolam 2 Latoppo/, 'Q25'), q100 = q6G(/^Kolam 2 Latoppo/, 'Q100'); // lembar 18 Kolam 2: mercu tetap c, panjang L, mulai penuh di mercu (ubah18.py)
      if (isFinite(c) && isFinite(L) && isFinite(q25) && isFinite(q100)) { const S18 = '18_DETAIL_KOLAM'; book.setA(S18, 'D9', L); book.setA(S18, 'D53', c); book.setA(S18, 'D13', q25); book.setA(S18, 'D14', q100); const t292 = book.rawAsli(S18, 291, 3); if (typeof t292 === 'string') book.setA(S18, 'D292', t292.replace(/pelimpah samping \d+(,\d+)? m/, 'pelimpah samping ' + fmt(L, 0) + ' m')); }
      if (!(isFinite(c) && isFinite(L) && k >= 2)) return; const col = (k >= 26 ? String.fromCharCode(64 + Math.floor(k / 26)) : '') + String.fromCharCode(65 + (k % 26));
      const ps = { 30: 1, 31: c, 32: c, 33: 0, 34: L, 35: 1.7, 42: 0 }; for (const r in ps) book.setA('20_CFD_KONTROL', col + r, ps[r]);
      ['Q2', 'Q25', 'Q50', 'Q100'].forEach((kk, i) => { const rows = indeksSR['K2|' + kk] || []; let m = 0; for (const r of rows) m = Math.max(m, num(book.get(SR, r, 6)) || 0); book.setA('20_CFD_KONTROL', col + (45 + i), Math.max(0.1, m)); }); } // debit lewat mercu tetap terbesar tiap kala (DATA_PENELUSURAN Os)
  }
  // kolam K1 / K2 (Excel revisi DATA_PENELUSURAN, outlet mercu tetap 6G): kolom jam, I, muka air, tinggi, Os, Ol, O, J = masuk pelimpah samping Kolam 2
  function kalaKolamR(b) { const g = window.WB[SR]; if (!g || !b.seriRK) return []; seriRevisi('', ''); const out = []; for (const k of ['Q2', 'Q25', 'Q50', 'Q100', 'Q1000']) if (indeksSR[b.seriRK + '|' + k]) out.push(k); return out; }
  function seriKolamR(b, kk) {
    if (!kalaKolamR(b).includes(kk)) return null; const rows = indeksSR[b.seriRK + '|' + kk], v = (r, c) => num(book.get(SR, r, c)), dua = b.seriRK === 'K2';
    const jam = [], kol = { Qs: [], I: [], H: [], O: [] }; for (const r of rows) { const j = v(r, 2); if (!isFinite(j)) continue; jam.push(j); kol.Qs.push(v(r, 3) || 0); kol.I.push(dua ? v(r, 9) || 0 : v(r, 3) || 0); kol.H.push(v(r, 5) || 0); kol.O.push(dua ? v(r, 6) || 0 : v(r, 8) || 0); }
    if (jam.length < 3) return null; const pada = (a, h) => { if (h <= jam[0]) return a[0]; for (let k = 1; k < jam.length; k++) if (h <= jam[k]) return a[k - 1] + (a[k] - a[k - 1]) * (h - jam[k - 1]) / Math.max(1e-9, jam[k] - jam[k - 1]); return a[a.length - 1]; };
    const out = { halus: { f: 10 } }; for (const k of dua ? ['Qs', 'I', 'H', 'O'] : ['I', 'H', 'O']) { out[k] = []; for (let i = 0; i < 145; i++) out[k].push(pada(kol[k], i / 6)); out.halus[k] = []; for (let m = 0; m <= 1440; m++) out.halus[k].push(pada(kol[k], m / 60)); } // 1 menit: puncak tepat (baris menit puncak Excel)
    out.Ipk = Math.max(...kol.Qs); out.revisi = true; return out;
  }
  // floodway baru (Excel desain akhir lembar 01, 02 dan DATA_FLOODWAY): nilai per label kolom C, deret per kala ulang tiap 5 menit sampai jam 12 (diambil tiap 10 menit)
  const SF = 'DATA_FLOODWAY'; let indeksSF = null;
  function nilaiLembarR(lembar, re) { const g = window.WB[lembar]; if (!g) return NaN; const r = g.findIndex((x) => x && re.test(String(x[0] || ''))); return r >= 0 ? num(book.A(lembar, 'C' + (r + 1))) : NaN; }
  function kalaFwRevisi() { const g = window.WB[SF]; if (!g) return []; const out = []; for (let r = 1; r < g.length; r++) { const k = g[r] && g[r][0]; if (typeof k === 'string' && !out.includes(k)) out.push(k); } return out; }
  function seriFwRevisi(kk) {
    const g = window.WB[SF]; if (!g) return null;
    if (!indeksSF) { indeksSF = {}; for (let r = 1; r < g.length; r++) if (g[r]) (indeksSF[g[r][0]] = indeksSF[g[r][0]] || []).push(r); }
    const rows = indeksSF[kk]; if (!rows) return null; const Qs = [], zr = [], Q = [], zk = [];
    for (let k = 0; k <= 144; k++) { const ada = k * 2 < rows.length, r = rows[Math.min(rows.length - 1, k * 2)]; const v = (c) => num(book.get(SF, r, c));
      Qs.push(ada ? v(3) || 0 : 0); zr.push(v(4)); Q.push(ada ? v(5) || 0 : 0); const z = v(6); zk.push(ada && isFinite(z) ? z : NaN); }
    return { Qs, zr, Q, zk };
  }
  // profil 01 langkah 1G: jarak, tanah, puncak dalam pipa, dasar dalam pipa, garis tekanan saat Q_d, tinggi tekanan di puncak dalam
  function profilFwRevisi() {
    const L = '01_FLOODWAY_BARU', g = window.WB[L]; if (!g) return null; const r0 = g.findIndex((x) => x && x[0] === 'Jarak dari inlet (m)'); if (r0 < 0) return null; const P = [];
    const kep = g[r0].map((v) => String(v == null ? '' : v)); const k = (re, d) => { const i = kep.findIndex((v) => re.test(v)); return i >= 0 ? i : d; }; // kolom dicari dari kepala tabel 1G
    const kT = k(/^Tanah/, 1), kC = k(/^Puncak dalam/, 2), kD = k(/^Dasar dalam/, 3), kH = k(/^Garis tekanan/, 4), kP = k(/^Tinggi tekanan di puncak/, 5), kM = k(/^Cara pemasangan/, -1);
    for (let r = r0 + 1; r < g.length; r++) { const x = num(book.get(L, r, 0)); if (!isFinite(x)) break; P.push({ x, t: num(book.get(L, r, kT)), c: num(book.get(L, r, kC)), d: num(book.get(L, r, kD)), h: num(book.get(L, r, kH)), p: num(book.get(L, r, kP)), m: kM >= 0 ? String(book.get(L, r, kM) || '') : '' }); }
    return P.length > 1 ? P : null;
  }
  // lubang air baku (Excel desain akhir lembar 03 langkah 3B dan 3C): tinggi ambang h_n dan sisi b
  const ALIAS25 = { 'Mercu pelimpah ogee di atas dasar': 'Mercu pelimpah utama di atas dasar', 'Lebar pelimpah ogee': 'Lebar pelimpah total', 'Debit lubang banjir pada MA Q1000': 'Debit celah pelimpah pada MA Q1000', 'Debit pelimpah pada Q1000': 'Debit pelimpah total pada Q1000' }; // label lembar 26 (Latuppa, celah tanpa lubang banjir) yang beda dari lembar 25
  const KOL03 = { L21: 'C', P1: 'D', B021: 'E' };
  function lubangRevisi(b) { const c = KOL03[b.seriR]; if (!c || !window.WB['03_BENDUNGAN']) return null; const cari = (re) => { const g = window.WB['03_BENDUNGAN']; const r = g.findIndex((x) => x && re.test(String(x[0] || ''))); return r >= 0 ? num(book.A('03_BENDUNGAN', c + (r + 1))) : NaN; };
    return { hn: cari(/^Tinggi ambang lubang di atas dasar/), b: cari(/^Sisi lubang persegi/) }; }
  function gantiH(x) { const b = st.b; if (!b || !b.seriR || !b.seriKol) return x; const H = r03(b, /^Tinggi bendungan \(dasar ke puncak\)/); return isFinite(H) ? String(x).replace(/\bH 50( m)?\b/g, 'H ' + fmt(H, 0) + '$1') : x; } // label lembar 14/25 yang masih menyebut H 50: tinggi mengikuti Excel desain akhir lembar 03
  function celahRevisi(b) { if (!b || !b.seriR) return null; const bc = r03(b, /^Lebar celah pelimpah di MAN/), dz = r03(b, /^Ruang banjir: mercu utama pelimpah di atas MAN/); return bc > 0 && dz > 0 ? { bc, dz } : null; } // ruang banjir: celah selebar b_c dari MAN sampai mercu utama (Excel desain akhir lembar 03 langkah 3A)
  function r03(b, re) { const c = KOL03[b.seriR]; const g = window.WB['03_BENDUNGAN']; if (!c || !g) return NaN; const r = g.findIndex((x) => x && re.test(String(x[0] || ''))); return r >= 0 ? num(book.A('03_BENDUNGAN', c + (r + 1))) : NaN; }
  // Excel revisi menggantikan masukan lembar 25 untuk P1: tanpa lubang banjir, muka air normal = mercu pelimpah, lebar pelimpah dari 03 (182.021 sudah sama)
  function pasangRevisi(b) {
    st.sumberR = null; if (!b.seriR || !window.WB['03_BENDUNGAN']) return;
    if (!b.seriKol) { // bendungan beton (L21, H10): masukan lembar 05 langkah 1 ikut Excel desain akhir lembar 03 (mercu, lebar pelimpah, lubang air baku), rumus 05 tetap menghitung penelusuran, jagaan dan kolam olak; penggeser DASHBOARD tetap bekerja
      const g5 = window.WB[S05] || [], ci = b.kol.charCodeAt(0) - 65, sr = (st.sumberR = { S: S05, r: {} }).r;
      for (const [lab, re, t] of [['Ambang lubang di atas dasar', /^Tinggi ambang lubang di atas dasar/, 'Excel desain akhir lembar 03 langkah 3B (lubang air baku di atas endapan 50 tahun)'], ['Sisi lubang persegi tanpa pintu', /^Sisi lubang persegi/, 'Excel desain akhir lembar 03 langkah 3C (lubang tanpa pintu hanya untuk air baku)'],
        ['Mercu pelimpah di atas dasar', /^Tinggi mercu pelimpah di atas dasar/, 'Excel desain akhir lembar 03 langkah 3A dan 3H'], ['Lebar pelimpah', /^Lebar pelimpah/, 'Excel desain akhir lembar 03 langkah 3A']]) {
        const r = g5.findIndex((x) => x && String(x[0] || '').startsWith(lab)) + 1, v = r03(b, re); if (!r || !isFinite(v)) continue;
        const raw = String(book.rawAsli(S05, r - 1, ci)); book.setA(S05, b.kol + r, raw[0] === '=' && /^=\s*-?[\d.]+/.test(raw) ? raw.replace(/^=\s*-?[\d.]+/, '=' + v) : v); sr[r] = t;
      }
      return;
    }
    const S = b.lembar25 || '25_BENDUNGAN_50M'; const g = window.WB[S];
    const baris = (re) => g.findIndex((x) => x && re.test(String(x[0] || ''))) + 1;
    const hs = r03(b, /^Tinggi mercu pelimpah di atas dasar/), B = r03(b, /^Lebar pelimpah/);
    const rM = baris(/^Muka air normal MAN di atas dasar/), rL = baris(/^Sisi lubang banjir/), rB = baris(/^Lebar pelimpah (ogee|total)/);
    if (rM && isFinite(hs)) book.setA(S, b.kol + rM, hs); if (rL) book.setA(S, b.kol + rL, 0); if (rB && isFinite(B)) book.setA(S, b.kol + rB, B);
    const sr = (st.sumberR = { S, r: {} }).r; const cat = (r, t) => { if (r) sr[r] = t; }; cat(rM, 'Excel desain akhir lembar 03 langkah 3A (MAN = ambang celah pelimpah)'); cat(rL, 'Excel desain akhir lembar 03: tanpa lubang banjir, lubang hanya untuk air baku'); cat(rB, 'Excel desain akhir lembar 03 langkah 3A');
    // tinggi bendungan dan ruang banjir (Excel desain akhir lembar 03 langkah 3A): puncak H, mercu utama pelimpah = MAN + Δz (celah pelimpah selebar b_c setinggi MAN)
    const H = r03(b, /^Tinggi bendungan \(dasar ke puncak\)/), dz = r03(b, /^Ruang banjir: mercu utama pelimpah di atas MAN/), rH = baris(/^Tinggi bendungan dari dasar sungai/), rS = baris(/^Mercu pelimpah (ogee|utama) di atas dasar/);
    if (rH && isFinite(H)) book.setA(S, b.kol + rH, H); if (rS && isFinite(hs)) book.setA(S, b.kol + rS, hs + (isFinite(dz) ? dz : 0));
    cat(rH, 'Excel desain akhir lembar 03 langkah 3A (ruang banjir)'); cat(rS, 'Excel desain akhir lembar 03 langkah 3A: mercu utama = MAN + Δz');
    // hasil penelusuran banjir lembar 25 diganti hasil Excel desain akhir lembar 03 langkah 3D (celah + mercu utama + lubang), sehingga jagaan, stabilitas dan muka hilir lembar 25 memakai angka yang sama
    const z0 = r03(b, /^Elevasi dasar sungai di as/);
    for (const [k, k3] of [['Q25', 'Q25'], ['Q100', 'Q100'], ['Q1000', 'Q1000'], ['PMF', 'QPMF']]) {
      const I = r03(b, new RegExp('^' + k3 + ': debit masuk')), O = r03(b, new RegExp('^' + k3 + ': debit keluar')), MA = r03(b, new RegExp('^' + k3 + ': muka air maksimum'));
      const rI = baris(new RegExp('^Debit masuk puncak ' + k + '$')), rO = baris(new RegExp('^Debit keluar puncak ' + k + '$')), rMA = baris(new RegExp('^MA maksimum ' + k + ' di atas dasar'));
      if (rI && isFinite(I)) book.setA(S, b.kol + rI, I); if (rO && isFinite(O)) book.setA(S, b.kol + rO, O); if (rMA && isFinite(MA) && isFinite(z0)) book.setA(S, b.kol + rMA, MA - z0);
      for (const r of [rI, rO, rMA]) cat(r, 'Excel desain akhir lembar 03 langkah 3D (celah + mercu utama + lubang)');
    }
  }
  // angka utama yang berasal dari penelusuran banjir diganti hasil Excel desain akhir lembar 03 (bendungan dengan deret DATA_PENELUSURAN)
  function angkaRevisi(b, lab) {
    if (b.fwR && window.WB['01_FLOODWAY_BARU']) { // floodway baru (Excel desain akhir lembar 01): NaN = baris lama yang tidak berlaku lagi
      const R1 = (re) => nilaiLembarR('01_FLOODWAY_BARU', re), P = profilFwRevisi();
      const F = [[/^Debit desain floodway dan turbin Q/, () => R1(/^Debit desain satu pipa/)], [/^Muka sungai Q25 di inlet/, () => R1(/^Muka air sungai Q25 di inlet/)], [/^Tinggi jatuh bersih/, () => R1(/^Tinggi jatuh bersih/)],
        [/^Daya PLTMH saat banjir desain/, () => R1(/^Daya PLTMH saat Q_d/)], [/^Energi tahunan mode banjir/, () => R1(/^Energi PLTMH harapan per tahun/) / 1000], [/^Tinggi tekan maksimum di pipa/, () => { const v = R1(/^Tinggi tekanan terbesar di dasar pipa/); return isFinite(v) ? v : P ? Math.max(...P.map((p) => p.p)) : NaN; }],
        [/^Energi tahunan bila ada intake|^Kelas pipa/, () => NaN]];
      for (const [re, fn] of F) if (re.test(lab)) return fn(); return null;
    }
    if (!b.seriR || !window.WB['03_BENDUNGAN']) return null; const z0 = r03(b, /^Elevasi dasar sungai di as/);
    const P = [[/^Q25 masuk/, () => r03(b, /^Q25: debit masuk/)], [/^Q25 keluar/, () => r03(b, /^Q25: debit keluar/)], [/^Elevasi MA PMF/, () => r03(b, /^QPMF: muka air maksimum/)], [/^Jagaan PMF/, () => r03(b, /^QPMF: jagaan/)],
      [/^MA maksimum Q25 di atas dasar/, () => r03(b, /^Q25: muka air maksimum/) - z0], [/^MA banjir cek di atas dasar/, () => r03(b, /^Q1000: muka air maksimum/) - z0], [/^Lubang dasar b × b/, () => r03(b, /^Sisi lubang persegi/)], [/^Lebar pelimpah/, () => r03(b, /^Lebar pelimpah/)]];
    for (const [re, f] of P) if (re.test(lab)) { const v = f(); return isFinite(v) ? v : null; } return null;
  }
  function pasangFwRevisi(ser, kk) {
    const d = seriFwRevisi(kk), P = profilFwRevisi(); if (!d || !P) return;
    const R1 = (re) => nilaiLembarR('01_FLOODWAY_BARU', re), R2 = (re) => nilaiLembarR('02_KOLAM_INLET', re);
    ser.Q = d.Q; ser.Qs = d.Qs; ser.zr = d.zr; ser.zkol = d.zk; ser.kunci = kk; ser.kalaAda = kalaFwRevisi();
    ser.L = P[P.length - 1].x; ser.Lrute = R1(/^Panjang rute pipa/); ser.zm = R1(/^Elevasi mercu pelimpah samping/); ser.zl = R1(/^Muka laut di outlet/); ser.Qd = R1(/^Debit desain satu pipa/);
    ser.kt = R1(/^Koefisien bukaan tetap turbin/); ser.eta = R1(/^Efisiensi turbin/); ser.D = R1(/^Diameter dalam pipa/); ser.tw = R1(/^Tebal dinding pipa/); ser.fD = R1(/^Faktor gesek/); ser.Hc = R1(/^Tebal timbunan (minimal )?di atas pipa/);
    ser.zkd = R1(/^Muka air kolam inlet saat Q_d/); ser.zg0 = R1(/^Elevasi tebing di inlet/); ser.zk = R2(/^Elevasi lantai kolam inlet( baru)?\s*$/); ser.zi = R2(/^Elevasi dasar dalam mulut pipa/); ser.Lk = R2(/^Panjang kolam inlet/); ser.hk = 0;
    ser.I = (P[0].d - P[P.length - 1].d) / ser.L;
    // daya PLTMH pada debit saat itu: turbin bukaan tetap H_n = k_t·Q², P = ρ·g·Q·H_n·η (Excel 01 langkah 1D)
    ser.P = d.Q.map((q) => 9.81 * q * ser.kt * q * q * ser.eta);
    // garis tekanan pada debit Q: muka kolam inlet dikurangi kehilangan Excel 1G (pada Q_d) yang diskalakan (Q/Q_d)²
    ser.prof = P; // dipakai gambar: ruas dorong pipa (Excel 1G kolom Cara pemasangan)
    const Hd = P.map((p) => [p.x, p.h]); ser.hglR = (x, Q, zk) => zk - (ser.zkd - zAt(Hd, x)) * Math.pow(Q / ser.Qd, 2);
    // gambar: garis panel diganti profil 1G (g sisi luar bawah, s dasar dalam, w puncak dalam, a sisi luar atas = puncak dalam + tebal dinding, t tanah)
    const tw = isFinite(ser.tw) ? ser.tw : 0.23; st.geo = { L: { g: P.map((p) => [p.x, p.d - tw]), s: P.map((p) => [p.x, p.d]), w: P.map((p) => [p.x, p.c]), a: P.map((p) => [p.x, p.c + tw]), t: P.map((p) => [p.x, p.t]) }, ekstra: {}, ukr: [], putus: {} };
  }
  function seriWaktu(b, kk) { // [I, h, O] kolom dari lembar penelusuran
    if (b.seriR) { const s = seriRevisi(b.seriR, kk); if (s) return s; }
    if (b.seriKol) { // lembar 25: kolom huruf I, h, O mulai baris 7, tiap 5 menit, diambil tiap 10 menit
      const K = b.seriKol[kk] || b.seriKol.Q25; const s = KARTU[tipe(b)].lembar; const ci = K.map((h) => [...h].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1); const I = [], H = [], O = [];
      for (let k = 0; k <= 144; k++) { const r = 6 + k * 2; I.push(num(book.get(s, r, ci[0])) || 0); H.push(num(book.get(s, r, ci[1])) || 0); O.push(num(book.get(s, r, ci[2])) || 0); }
      return { I, H, O };
    }
    const c = b.seri[kk]; const s = KARTU[tipe(b)].lembar; const I = [], H = [], O = [];
    // seri Excel tiap 10 menit (145 baris) atau tiap 2 menit (721 baris, lembar 05): diambil tiap 10 menit
    const langkah = typeof num(book.get(s, 6 + 700, c[0])) === 'number' && isFinite(num(book.get(s, 6 + 700, c[0]))) ? 5 : 1;
    for (let k = 0; k <= 144; k++) { const r = 6 + k * langkah; I.push(num(book.get(s, r, c[0])) || 0); H.push(num(book.get(s, r, c[1])) || 0); O.push(num(book.get(s, r, c[2])) || 0); }
    return { I, H, O };
  }
  // deret waktu berjudul (Excel 08 langkah G): kolom 'jam' + kolom '<judul> <kala>', diinterpolasi ke 145 titik tiap 10 menit
  function kalaSeriJudul(b) { const J = b.seriJudul, G = window.WB[J.lembar] || []; const out = [];
    for (const row of G) { if (!row) continue; for (const v of row) if (typeof v === 'string' && v.startsWith(J.H + ' Q')) { const k = v.slice(J.H.length + 1); if (/^Q\d+$/.test(k) && !out.includes(k)) out.push(k); } if (out.length) break; }
    return out; }
  function seriJudul(b, kk) {
    const J = b.seriJudul, s = J.lembar, G = window.WB[s] || []; let rH = -1, cH = -1;
    for (let r = 0; r < G.length && rH < 0; r++) { const row = G[r] || []; const c = row.indexOf(J.H + ' ' + kk); if (c >= 0) { rH = r; cH = c; } }
    const kosong = (n) => Array(n || 145).fill(0); if (rH < 0) return { I: kosong(), H: kosong(), O: kosong(), Qs: kosong() };
    const row = G[rH]; let cJ = -1; row.forEach((v, c) => { if (v === 'jam' && c < cH) cJ = c; });
    const kol = (lab) => row.indexOf(lab + ' ' + kk);
    // tabel 15 menit merujuk hitungan rinci tiap 1 menit (mis. =CO6, =CO21): deret dibaca dari hitungan rinci itu agar puncak tidak terlewat
    const huruf = (t) => [...t].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1;
    const rujuk = (c) => { const m1 = /^=\$?([A-Z]+)\$?(\d+)$/.exec((G[rH + 1] || [])[c] || ''), m2 = /^=\$?([A-Z]+)\$?(\d+)$/.exec((G[rH + 2] || [])[c] || '');
      const j1 = num(book.get(s, rH + 1, cJ)), j2 = num(book.get(s, rH + 2, cJ));
      if (!m1 || !m2 || m1[1] !== m2[1] || !(j2 > j1)) return null; return { c: huruf(m1[1]), r0: +m1[2] - 1, rpj: (+m2[2] - +m1[2]) / (j2 - j1) }; };
    const baca = (c) => { if (c < 0 || cJ < 0) return null; const R = rujuk(c); if (!R) return null; const n = Math.round(24 * R.rpj) + 1, v = [];
      for (let k = 0; k < n; k++) { const x = num(book.get(s, R.r0 + k, R.c)); v.push(isFinite(x) ? x : 0); } return { v, f: R.rpj / 6 }; };
    const bacaTabel = (c) => { const jam = [], v = []; if (c < 0 || cJ < 0) return kosong();
      for (let r = rH + 1; r < G.length; r++) { const h = num(book.get(s, r, cJ)); if (!isFinite(h)) break; jam.push(h); const x = num(book.get(s, r, c)); v.push(isFinite(x) ? x : 0); }
      const o = []; for (let i = 0; i < 145; i++) { const h = i / 6; let q = v.length ? v[v.length - 1] : 0; for (let k = 1; k < jam.length; k++) if (h >= jam[k - 1] && h <= jam[k]) { q = v[k - 1] + (v[k] - v[k - 1]) * (h - jam[k - 1]) / Math.max(1e-9, jam[k] - jam[k - 1]); break; } o.push(q); }
      return o; };
    const out = {}, halus = {}; let f = null;
    const daftar = [['I', kol(J.I)], ['H', cH], ['O', kol(J.O)]]; if (J.Q) daftar.push(['Qs', kol(J.Q)]); // kolam dalam sungai: tanpa deret sungai terpisah
    for (const [k, c] of daftar) { const h = baca(c);
      if (h && (f === null || f === h.f)) { f = h.f; halus[k] = h.v; out[k] = []; for (let i = 0; i < 145; i++) out[k].push(interp(h.v, i * f)); } else out[k] = bacaTabel(c); }
    if (f && halus.I && halus.H && halus.O && (halus.Qs || !J.Q)) out.halus = Object.assign(halus, { f });
    return out;
  }
  // debit masuk puncak per kala ulang dari ringkasan Excel 08 (Tabel K2: '<kolam> debit masuk puncak (m³/s)' × baris 'Q2'...), tanpa menghitung ulang seluruh penelusuran
  function puncakMasukKolam(b, kk) {
    const J = b.seriJudul, G = window.WB[J.lembar] || [], nm = J.H.replace(/^kedalaman\s+/, '') + ' debit masuk puncak';
    for (let r = 0; r < G.length; r++) { const row = G[r] || []; const c = row.findIndex((v) => typeof v === 'string' && v.startsWith(nm)); if (c < 0) continue;
      const c0 = row.indexOf('kala ulang'); if (c0 < 0) break; for (let k = r + 1; k < r + 12; k++) if ((G[k] || [])[c0] === kk) { const v = num(book.get(J.lembar, k, c)); if (isFinite(v)) return v; } break; }
    return Math.max(...seriJudul(b, kk).I);
  }
  // Excel 08 Tabel K2: puncak tanggul kolam h_p = mercu ruas pelimpah darurat; tanggul utama lebih tinggi sebesar
  // ('<kolam> jagaan ke tanggul utama (m)' − '<kolam> jagaan ke puncak tanggul (m)'). null bila kolom tidak ada.
  function tinggiTanggulUtama(b) {
    const J = b.seriJudul; if (!J) return null; const G = window.WB[J.lembar] || [], nm = J.H.replace(/^kedalaman\s+/, '');
    for (let r = 0; r < G.length; r++) { const row = G[r] || []; const cU = row.findIndex((v) => typeof v === 'string' && v.startsWith(nm + ' jagaan ke tanggul utama')); if (cU < 0) continue;
      const cP = row.findIndex((v) => typeof v === 'string' && v.startsWith(nm + ' jagaan ke puncak tanggul')); if (cP < 0) return null;
      const d = num(book.get(J.lembar, r + 1, cU)) - num(book.get(J.lembar, r + 1, cP)); return isFinite(d) && d > 0 ? d : null; }
    return null;
  }
  // ---------- kolam retensi Bd (Excel desain 02 langkah 13, kolom H): ukuran, penelusuran Modified Puls tiap 5 menit, tanggul keliling ----------
  const S02 = '02_BENDUNG';
  function blokBd() { const g = window.WB[S02] || []; const r0 = g.findIndex((x) => x && /^LANGKAH \d+ \([A-Z]\)\. Opsi Bd: kolam/.test(String(x[0] || ''))); if (r0 < 0) return null;
    let r1 = g.length; for (let r = r0 + 1; r < g.length; r++) if (/^LANGKAH \d+/.test(String((g[r] || [])[0] || ''))) { r1 = r; break; } return [r0, r1]; }
  function barisBd(re) { const B = blokBd(); if (!B) return -1; const g = window.WB[S02]; for (let r = B[0]; r < B[1]; r++) if (re.test(String((g[r] || [])[0] || ''))) return r; return -1; }
  function nBd(re) { const r = barisBd(re); return r < 0 ? NaN : num(book.get(S02, r, 7)); }
  function kalaKolamBd() { const B = blokBd(); if (!B) return []; const g = window.WB[S02], out = [];
    for (let r = B[0]; r < B[1]; r++) for (const v of g[r] || []) { const m = typeof v === 'string' && /^Penelusuran kolam Bd (Q\d+)/.exec(v); if (m && !out.includes(m[1])) out.push(m[1]); }
    return out.sort((a, c) => +a.slice(1) - +c.slice(1)); }
  function seriKolamBd(kk) { // deret I, h di atas mercu, O tiap Δt Excel; H = kedalaman di atas lantai = h_k + h
    const B = blokBd(); if (!B) return null; const g = window.WB[S02]; let rH = -1, cH = -1;
    for (let r = B[0]; r < B[1] && rH < 0; r++) { const c = (g[r] || []).findIndex((v) => typeof v === 'string' && v.startsWith('Penelusuran kolam Bd ' + kk + ' ')); if (c >= 0) { rH = r; cH = c; } }
    if (rH < 0) return null; const kep = g[rH + 1] || [];
    const cari = (lab, c0) => { for (let c = c0; c < c0 + 14; c++) if (String(kep[c] == null ? '' : kep[c]).startsWith(lab)) return c; return -1; };
    const cI = cari('I (m³/s)', cH), cHh = cari('h (m)', cI), cO = cari('O (m³/s)', cI); if (cI < 0 || cHh < 0 || cO < 0) return null;
    const rM = barisBd(/^M2\. Penelusuran banjir kolam Bd/), mD = rM >= 0 ? /Δt (\d+(?:[.,]\d+)?) menit/.exec(String(g[rM][0])) : null, dtm = mD ? +mD[1].replace(',', '.') : 5;
    const hk = nBd(/^Kedalaman air normal kolam/), I = [], H = [], O = [];
    for (let r = rH + 2; r < g.length; r++) { const vi = num(book.get(S02, r, cI)); if (!isFinite(vi)) break; I.push(vi); H.push(hk + (num(book.get(S02, r, cHh)) || 0)); O.push(num(book.get(S02, r, cO)) || 0); }
    if (I.length < 3) return null; const f = 10 / dtm, out = { I: [], H: [], O: [] };
    for (let i = 0; i < 145; i++) { out.I.push(interp(I, i * f)); out.H.push(interp(H, i * f)); out.O.push(interp(O, i * f)); }
    out.halus = { I, H, O, f }; out.dtMenit = dtm; out.Ipk = Math.max(...I); out.Opk = Math.max(...O); return out;
  }
  function geoKolamBd() { // potongan melintang skematik dari ukuran Excel 02 langkah 13 (nol = lantai kolam)
    const zl = nBd(/^Elevasi lantai kolam/), hk = nBd(/^Kedalaman air normal kolam/), Ak = nBd(/^Luas muka air efektif/), Lk = nBd(/^Panjang kolam/), zbt = nBd(/^Elevasi tanah terendah di garis batas/);
    const ztr = nBd(/^Elevasi tanah rerata di ruas tanggul/), F = nBd(/^Jagaan tanggul kolam/), El = nBd(/^Muka air kolam maksimum Q100/), htm = nBd(/^Tinggi tanggul maksimum/), hr = nBd(/^Tinggi rerata tanggul/);
    const rB = barisBd(/^Lebar puncak tanggul/), bt = rB >= 0 ? num(book.get(S02, rB, 7)) : 4, mL = rB >= 0 ? /lereng 1:(\d+(?:[.,]\d+)?)/.exec(String(window.WB[S02][rB][0])) : null, m = mL ? +mL[1].replace(',', '.') : 2;
    const zT = zbt + htm - zl, zG = ztr - zl, zB = zbt - zl, Bw = Ak / Lk, Wf = Math.max(4, Bw - 2 * m * hk);
    const xa = 8, xb = xa + m * (zT - zG), xc = xb + bt, xd = xc + m * zT, xe = xd + Wf, xf = xe + m * zT, xg = xf + bt, xh = xg + m * (zT - zB), xi = xh + 8;
    const g = [[0, zG], [xa, zG], [xb, zT], [xc, zT], [xd, 0], [xe, 0], [xf, zT], [xg, zT], [xh, zB], [xi, zB]];
    const zMa = El - zl, ukr = [
      { lab: 'mercu bendung Bd di atas lantai', x1: xd + 0.12 * Wf, z1: 0, x2: xd + 0.12 * Wf, z2: hk, n: hk, sat: 'm', arah: 'v' },
      { lab: 'tinggi air kolam maksimum', x1: xd + 0.42 * Wf, z1: 0, x2: xd + 0.42 * Wf, z2: zMa, n: zMa, sat: 'm', arah: 'v' },
      { lab: 'puncak tanggul di atas lantai', x1: xc, z1: 0, x2: xc, z2: zT, n: zT, sat: 'm', arah: 'v' },
      { lab: 'jagaan', x1: xf, z1: zMa, x2: xf, z2: zT, n: F, sat: 'm', arah: 'v' },
      { lab: 'tanggul tertinggi di atas tanah terendah', x1: xh + 1.5, z1: zB, x2: xh + 1.5, z2: zT, n: htm, sat: 'm', arah: 'v' },
      { lab: 'tanggul rerata di atas tanah', x1: xa - 1.5, z1: zG, x2: xa - 1.5, z2: zT, n: isFinite(hr) ? hr : zT - zG, sat: 'm', arah: 'v' },
      { lab: 'lebar rerata muka air (luas / panjang kolam)', x1: xd + m * hk, z1: hk, x2: xe - m * hk, z2: hk, n: Bw, sat: 'm', arah: 'h' },
      { lab: 'lebar puncak', x1: xf, z1: zT, x2: xg, z2: zT, n: bt, sat: 'm', arah: 'h' },
      { lab: '1 :', x1: (xc + xd) / 2 - 1.2, z1: zT / 2, x2: (xc + xd) / 2 - 1.2, z2: zT / 2, n: m, sat: '', arah: 't' }
    ].filter((u) => isFinite(u.n) && isFinite(u.x1) && isFinite(u.z2));
    return { L: { g, w: [[0, -99], [xi, -99]] }, ekstra: {}, ukr, putus: {}, kolamBd: { zl, hk, zT, zG, zB, xb, xd, xe, xg, m, El, F, xi } };
  }
  // deret waktu berjudul di satu baris kepala (mis. 09 Tabel E1: 'jam', 'Q floodway Q25', ...): kolom 'jam' terdekat di kirinya, diinterpolasi ke 145 titik tiap 10 menit
  function kalaDeret(s, awal) { const G = window.WB[s] || []; const out = [];
    for (const row of G) { if (!row) continue; for (const v of row) if (typeof v === 'string' && v.startsWith(awal + ' Q')) { const k = v.slice(awal.length + 1).split(' ')[0]; if (/^Q\d+$/.test(k) && !out.includes(k)) out.push(k); } if (out.length) break; }
    return out; }
  function bacaDeret(s, judul) {
    const G = window.WB[s] || []; let rH = -1, c = -1;
    for (let r = 0; r < G.length && rH < 0; r++) { const row = G[r] || []; const k = row.indexOf(judul); if (k >= 0) { rH = r; c = k; } }
    const o = Array(145).fill(0); if (rH < 0) return o; let cJ = -1; G[rH].forEach((v, k) => { if (v === 'jam' && k < c) cJ = k; }); if (cJ < 0) return o;
    const jam = [], v = []; for (let r = rH + 1; r < G.length; r++) { const h = num(book.get(s, r, cJ)); if (!isFinite(h)) break; jam.push(h); const x = num(book.get(s, r, c)); v.push(isFinite(x) ? x : 0); }
    for (let i = 0; i < 145; i++) { const h = i / 6; let q = v.length ? v[v.length - 1] : 0; for (let k = 1; k < jam.length; k++) if (h >= jam[k - 1] && h <= jam[k]) { q = v[k - 1] + (v[k] - v[k - 1]) * (h - jam[k - 1]) / Math.max(1e-9, jam[k] - jam[k - 1]); break; } o[i] = q; }
    return o;
  }
  // interpolasi deret waktu: kubik Hermite monoton (Fritsch dan Butland 1984), gerak muka air dan debit mulus tanpa patahan tiap titik data, tidak melampaui titik data
  const interp = (arr, t) => { const n = arr.length, i = Math.max(0, Math.min(n - 1.001, t)), i0 = Math.floor(i), s = i - i0, p1 = arr[i0], p2 = arr[i0 + 1];
    const p0 = i0 > 0 ? arr[i0 - 1] : p1, p3 = i0 + 2 < n ? arr[i0 + 2] : p2; if (!(isFinite(p0) && isFinite(p1) && isFinite(p2) && isFinite(p3))) return p1 + (p2 - p1) * s;
    const d0 = i0 > 0 ? p1 - p0 : p2 - p1, d1 = p2 - p1, d2 = i0 + 2 < n ? p3 - p2 : p2 - p1, m1 = d0 * d1 > 0 ? 2 * d0 * d1 / (d0 + d1) : 0, m2 = d1 * d2 > 0 ? 2 * d1 * d2 / (d1 + d2) : 0, s2 = s * s, s3 = s2 * s;
    return (2 * s3 - 3 * s2 + 1) * p1 + (s3 - 2 * s2 + s) * m1 + (-2 * s3 + 3 * s2) * p2 + (s3 - s2) * m2; };
  // kanvas animasi: ukuran piksel hanya diubah bila berubah (mengubah width tiap bingkai mengalokasi ulang kanvas dan membuat gerak tersendat)
  function siapKanvas(cv, W, H, pr) { const w = Math.round(W * pr), h = Math.round(H * pr); if (cv.width !== w || cv.height !== h) { cv.width = w; cv.height = h; } const x = cv.getContext('2d'); if (x.reset) x.reset(); x.setTransform(pr, 0, 0, pr, 0, 0); x.clearRect(0, 0, W, H); return x; }
  const acakT = (a, b) => { const v = Math.sin(a * 127.1 + b * 311.7) * 43758.5453; return v - Math.floor(v); }; // bilangan semu tetap (buih tidak berkedip acak tiap bingkai)

  // ---------- model muka air tiap jenis ----------
  // mengembalikan {W: garis muka air, tingkat: angka utama untuk cek luap, info}
  function hitungAir(b, t) {
    const g = st.geo.L; const j = b.jenis;
    if (j === 'bendung' || j === 'sabo' || j === 'checkdam') {
      const Q = st.ser.Q[Math.round(t)] !== undefined ? interp(st.ser.Q, t) : 0;
      return b.tipe === 'bendungGerak' ? airBG(b, Q) : airBendung(Q);
    }
    return hitungAirLain(b, t);
  }
  // bendung gerak: pintu mengatur muka air hulu (Excel 07: z_t, z_m, MA Q100, MA Q1000 dengan pelimpah darurat)
  function airBG(b, Q) {
    const g = st.geo.L, s7 = '07_BENDUNG_GERAK', A = (r) => num(book.A(s7, b.kol + r));
    const z0 = A(7), Qa = A(19), Q100 = A(17), Q1000 = A(18), hg = A(11);
    const titik = [[0, A(12) - z0], [Qa, A(13) - z0], [Q100, A(31) - z0], [Q1000, A(47) - z0]];
    let hu = titik[0][1];
    for (let i = 1; i < titik.length; i++) { const [q0, h0] = titik[i - 1], [q1, h1] = titik[i]; if (Q >= q0) hu = Q >= q1 && i < titik.length - 1 ? h1 : h0 + (h1 - h0) * Math.min(1, (Q - q0) / Math.max(1e-6, q1 - q0)); }
    let hn = A(26) * Math.pow(Math.max(Q, 0) / Q100, 0.6);
    const GK = garisKala();
    if (GK.length) { // muka air hulu dan hilir dari garis wQ Excel 07 (di bawah Q2: dari muka air normal z_t)
      hu = zKala(Q, 0, titik[0][1], GK);
      const xe0 = Math.max(...g.s.map((p) => p[0]), ...g.g.map((p) => p[0])); const zA = g.s[g.s.length - 1][1]; hn = Math.max(0.05, zKala(Q, xe0, zA, GK) - zA);
    }
    const zc = Math.max(...g.s.map((p) => p[1])); let xg0 = Infinity, xg1 = -Infinity;
    g.s.forEach((p) => { if (Math.abs(p[1] - zc) < 1e-9) { xg0 = Math.min(xg0, p[0]); xg1 = Math.max(xg1, p[0]); } });
    const xs = g.s.map((p) => p[0]), xe = Math.max(...xs, ...g.g.map((p) => p[0])); const zAkhir = g.s[g.s.length - 1][1];
    const tail = zAkhir + hn;
    // pintu dibuka sebagian: air ditahan daun pintu (muka air patah di pintu); pintu diangkat penuh: air mengalir terus di atas ambang lalu turun ke hilir
    const W = Q >= Qa ? [[g.g[0][0], hu], [xg1, hu], [xg1 + 0.01, tail], [xe, tail]] : [[g.g[0][0], hu], [xg0, hu], [xg0, -99], [xg1, -99], [xg1, tail], [xe, tail]];
    // bukaan pintu: debit kecil pintu dibuka sebagian, di atas Qa pintu diangkat penuh
    const buka = Q >= Qa ? hg + 0.5 : Math.max(0.15, Math.min(hg, 0.25 + (A(13) - z0) * 0.5 * Q / Math.max(1, Qa)));
    st.bukaPintu = { x0: xg0, x1: xg1, buka, Q, Qa, hg };
    return { W, Q, tingkat: hu, dasar: 0, info: T('Debit sekarang') + ' ' + fmt(Q, 1) + ' m³/s. ' + T(Q >= Qa ? 'Pintu diangkat penuh, banjir lewat bebas' : 'Pintu dibuka sebagian untuk menjaga muka air hulu') };
  }
  // muka air per kala ulang dari garis wQ2..wQ1000 di 90_BANTU_GAMBAR (langkah muka air per kala ulang di tiap lembar Excel)
  // debit di antara dua kala ulang: interpolasi linear; di bawah Q2: kedalaman ∝ (Q/Q2)^(2/3) dari dasar acuan
  function garisKala() { const g = st.geo.L; return KALA.map((K) => ({ Q: debitKala(st.b, K.k), L: g['w' + K.k] })).filter((o) => o.L && isFinite(o.Q)).sort((a, c) => a.Q - c.Q); }
  function zKala(Q, x, dasarAcuan, GK) {
    GK = GK || garisKala(); if (!GK.length) return null; const z = GK.map((o) => zAt(o.L, x, 'r'));
    if (Q <= GK[0].Q) return dasarAcuan + (z[0] - dasarAcuan) * Math.pow(Math.max(Q, 0) / GK[0].Q, 2 / 3);
    for (let i = 1; i < GK.length; i++) if (Q <= GK[i].Q) return z[i - 1] + (z[i] - z[i - 1]) * (Q - GK[i - 1].Q) / Math.max(1e-6, GK[i].Q - GK[i - 1].Q);
    const n = GK.length - 1; return n ? z[n] + (z[n] - z[n - 1]) * (Q - GK[n].Q) / Math.max(1e-6, GK[n].Q - GK[n - 1].Q) : z[n];
  }
  function airBendung(Q) {
    const g = st.geo.L;
    const GK = garisKala();
    if (GK.length) {
      const s = g.s, w = g.w, e = g.e;
      const zc = Math.max(...s.map((p) => p[1]));
      let xc0 = Infinity, xc1 = -Infinity;
      s.forEach((p) => { if (Math.abs(p[1] - zc) < 1e-9) { xc0 = Math.min(xc0, p[0]); xc1 = Math.max(xc1, p[0]); } });
      const wv = w.filter((p) => p[1] > -90); const xe = wv[wv.length - 1][0]; const sbE = zAt(s, xe);
      const kT = (zKala(Q, xe, sbE, GK) - sbE) / Math.max(1e-6, wv[wv.length - 1][1] - sbE);
      const W = w.map(([x, z]) => {
        if (z <= -90) return [x, z];
        if (x <= xc1 + 1e-9) return [x, zKala(Q, x, zc, GK)]; // hulu dan di atas mercu: langsung dari garis Excel
        const sb = Math.max(zAt(s, x), e ? Math.max(-90, zAt(e, x)) : -99);
        return [x, sb + (z - sb) * Math.max(0, kT)]; // hilir: bentuk garis w desain, kedalaman mengikuti muka air hilir Excel
      });
      const hulu = Math.max(...W.filter((p) => p[0] <= xc1 && p[1] > -90).map((p) => p[1]));
      return { W, Q, tingkat: hulu, dasar: zc, info: T('Debit sekarang') + ' ' + fmt(Q, 1) + ' m³/s' };
    }
    {
      const Qd = st.ser.Qd; const k = Math.pow(Math.max(Q, 0) / Qd, 2 / 3);
      const s = g.s, w = g.w, e = g.e;
      const zc = Math.max(...s.map((p) => p[1]));
      let xc0 = Infinity, xc1 = -Infinity;
      s.forEach((p) => { if (Math.abs(p[1] - zc) < 1e-9) { xc0 = Math.min(xc0, p[0]); xc1 = Math.max(xc1, p[0]); } });
      const W = w.map(([x, z]) => {
        if (z <= -90) return [x, z];
        const sb = Math.max(zAt(s, x), e ? Math.max(-90, zAt(e, x)) : -99);
        if (x <= xc0 && z > zc) return [x, zc + (z - zc) * k];
        if (x <= xc1) return [x, zc + (z - zc) * k]; // di atas mercu
        return [x, sb + (z - sb) * k];
      });
      const hulu = Math.max(...W.filter((p) => p[0] <= xc1).map((p) => p[1]));
      return { W, Q, tingkat: hulu, dasar: zc, info: T('Debit sekarang') + ' ' + fmt(Q, 1) + ' m³/s' };
    }
  }
  // muka air hilir bendungan: datar setinggi muka sungai di ujung hilir (kedalaman ∝ (O/Omaks)^(2/3)), juga di dalam kolam olak
  function muHilir(kO) {
    const g = st.geo.L; const w = g.w.filter((p) => p[1] > -90); const xe = w[w.length - 1][0]; const sb = zAt(g.s, xe);
    return sb + Math.max(0.1, (w[w.length - 1][1] - sb) * kO);
  }
  function airBendungan(h, O) {
    const g = st.geo.L; const kO = Math.pow(Math.max(O, 0) / st.ser.Omax, 2 / 3); let hulu = true;
    const tl = muHilir(kO); return g.w.map(([x, z]) => { if (z <= -90) { hulu = false; return [x, z]; } if (hulu) return [x, h]; const sb = zAt(g.s, x); return [x, Math.max(sb + 0.05, tl)]; });
  }
  // bendungan urugan: muka waduk mendatar sampai memotong muka lereng hulu (garis luar r), muka hilir dari titik potong lereng hilir sampai ujung
  function potongLereng(line, z, dariKanan) {
    const P = dariKanan ? [...line].reverse() : line;
    for (let i = 1; i < P.length; i++) { const [x0, z0] = P[i - 1], [x1, z1] = P[i]; if (z0 < z && z1 >= z) return x0 + (x1 - x0) * (z - z0) / Math.max(1e-9, z1 - z0); }
    return P[P.length - 1][0];
  }
  function airUrugan(h, tl) {
    const r = st.geo.L.r, xs = r.map((p) => p[0]), x0 = Math.min(...xs), x1 = Math.max(...xs);
    const xi = potongLereng(r, h, false), xd = potongLereng(r, tl, true);
    return [[x0, h], [xi, h], [xi, -99], [xd, -99], [xd, tl], [x1, tl]];
  }
  function hitungAirLain(b, t) {
    const g = st.geo.L; const j = b.jenis;
    if (j === 'bendungan') {
      const S = st.ser; const h = interp(S.H, t); const O = interp(S.O, t); const I = interp(S.I, t);
      const kO = Math.pow(Math.max(O, 0) / S.Omax, 2 / 3); const tl = muHilir(kO);
      let hulu = true;
      const tlU = b.seriKol ? Math.max(0.05, Math.pow(n25(b, 'Manning alur sungai') * Math.max(O, 0) / n25(b, 'Lebar alur sungai hilir') / Math.sqrt(n25(b, 'Kemiringan dasar sungai hilir')), 0.6)) : 0; // Manning lebar, rumus sama Excel 25 'Kedalaman air hilir'
      const W = b.seriKol ? airUrugan(h, tlU) : g.w.map(([x, z]) => {
        if (z <= -90) { hulu = false; return [x, z]; }
        if (hulu) return [x, h];
        const sb = zAt(g.s, x); return [x, Math.max(sb + 0.05, tl)];
      });
      const msP = b.seriKol ? n25(b, 'Mercu pelimpah ogee di atas dasar') : num(st.geo.ekstra['mercu pelimpah']); const lewat = isFinite(msP) && h > msP + 0.05;
      if (S.Ol) { // Excel revisi: banjir lewat pelimpah, lubang tanpa pintu hanya untuk air baku
        const Ol = interp(S.Ol, t), Os = interp(S.Os, t), lb = st.lubR ? st.lubR.b : NaN;
        const cel = celahRevisi(b), man = cel ? msP - cel.dz : NaN, tempat = ' ' + T(b.seriKol ? '(pelimpah ada di tumpuan; alirannya terlihat di Bagian yang dilihat: Bendungan dan pelimpah)' : '(pelimpah ada di bagian lain dari as; alirannya terlihat di Bagian yang dilihat: Pelimpah)');
        const tPel = cel ? (Os > 0.05 ? (h > msP + 0.02 ? TF('Banjir keluar lewat pelimpah {0} m³/s: celah {1} m terisi {2} m di atas MAN dan mercu utama terlimpasi {3} m', fmt(Os, 1), fmt(cel.bc, 1), fmt(h - man, 2), fmt(h - msP, 2)) : TF('Banjir keluar lewat celah pelimpah {0} m setinggi MAN: {1} m³/s, muka air {2} m di atas ambang celah, mercu utama belum terlimpasi', fmt(cel.bc, 1), fmt(Os, 1), fmt(Math.max(0, h - man), 2))) + tempat : T('Muka waduk di bawah ambang celah pelimpah: banjir tertahan di waduk'))
          : Os > 0.05 ? TF('Banjir melimpas di pelimpah {0} m³/s, setinggi {1} m', fmt(Os, 1), fmt(Math.max(0, h - msP), 2)) + tempat : T('Muka waduk di bawah mercu pelimpah: banjir tertahan di waduk');
        return { W, Q: I, O, Ol, tingkat: h, info: TF('Air masuk {0} m³/s, keluar {1} m³/s', fmt(I, 1), fmt(O, 1)) + '. ' + tPel
          + '. ' + TF('Lubang air baku {0} × {0} m tanpa pintu mengalirkan {1} m³/s', fmt(lb, 1), fmt(Ol, 2)) };
      }
      if (b.seriKol) { const bl = n25(b, 'Sisi lubang banjir'), man = n25(b, 'Muka air normal MAN');
        return { W, Q: I, O, tingkat: h, info: TF('Air masuk {0} m³/s, keluar {1} m³/s', fmt(I, 1), fmt(O, 1)) + '. ' + (lewat ? TF('Air melimpas di pelimpah ogee samping setinggi {0} m (pelimpah ada di tumpuan, tidak tampak di potongan ini)', fmt(h - msP, 2))
          : bl > 0 && h > man + 0.02 ? TF('Air keluar lewat lubang banjir {0} × {0} m tanpa pintu di terowongan tumpuan (ambang setinggi MAN)', fmt(bl, 1)) : T('Muka waduk di bawah mercu pelimpah: air tertahan di waduk')) };
      }
      return { W, Q: I, O, tingkat: h, info: TF('Air masuk {0} m³/s, keluar {1} m³/s', fmt(I, 1), fmt(O, 1)) + (lewat ? '. ' + TF('Air juga melimpas di pelimpah setinggi {0} m (pelimpah ada di bagian lain dari as; alirannya terlihat di Bagian yang dilihat: Bendungan dan pelimpah)', fmt(h - msP, 2)) : '') };
    }
    if (j === 'kolam') {
      let h;
      if (st.ser.halus) h = interp(st.ser.halus.H, t * st.ser.halus.f);
      else if (st.ser.H) h = interp(st.ser.H, t);
      else { const f = Math.min(1, t / 40); h = st.ser.hStat * (f < 1 ? f : (t > 110 ? Math.max(0, 1 - (t - 110) / 35) : 1)); }
      const xs = g.g.map((p) => p[0]); const kB = st.geo.kolamBd; const W = kB ? [[xs[0], -99], [kB.xb, -99], [kB.xb, h], [kB.xg, h], [kB.xg, -99], [xs[xs.length - 1], -99]] : [[xs[0], h], [xs[xs.length - 1], h]]; // kolam Bd: tanah di luar tanggul lebih rendah dari puncak tanggul
      if (st.ser.Qs) { const S = st.ser, Hs = S.halus, sel = (k) => (Hs ? interp(Hs[k], t * Hs.f) : interp(S[k], t)); const I = sel('I'), O = sel('O');
        return { W, tingkat: h, info: (I < -0.05 ? TF(S.revisi ? 'Sungai di depan kolam {0} m³/s dan mulai surut: air kolam kembali ke sungai lewat pelimpah samping {1} m³/s, keluar lewat mercu tetap {2} m³/s' : 'Sungai di depan kolam {0} m³/s dan mulai surut: air kolam kembali ke sungai lewat pelimpah samping {1} m³/s, keluar lewat pipa {2} m³/s', fmt(sel('Qs'), 1), fmt(-I, 1), fmt(O, 2)) : TF(S.revisi ? 'Sungai di depan kolam {0} m³/s, masuk lewat pelimpah samping {1} m³/s, keluar lewat mercu tetap {2} m³/s' : 'Sungai di depan kolam {0} m³/s, masuk lewat pelimpah samping {1} m³/s, keluar lewat pipa {2} m³/s', fmt(sel('Qs'), 1), fmt(I, 1), fmt(O, 2))) + (I < -0.05 ? '' : h < 0.05 && I < 0.05 ? '. ' + T('Muka sungai belum mencapai mercu pelimpah samping, kolam masih kosong') : '') }; }
      if (b.kolamBd && st.ser.H) { const kb = st.geo.kolamBd, S = st.ser, Hs = S.halus, sel = (k) => (Hs ? interp(Hs[k], t * Hs.f) : interp(S[k], t)), I = sel('I'), O = sel('O');
        return { W, tingkat: h, info: (I < 0.05 && h <= kb.hk + 0.005 ? TF('Muka air kolam setinggi mercu bendung Bd +{0} m (air normal)', fmt(kb.zl + kb.hk, 2)) : TF('Banjir masuk kolam {0} m³/s, keluar di atas mercu bendung Bd {1} m³/s, muka air kolam +{2} m', fmt(I, 1), fmt(O, 1), fmt(kb.zl + h, 2))) }; }
      return { W, tingkat: h, info: st.ser.H ? TF('Air masuk {0} m³/s, keluar {1} m³/s', fmt(interp(st.ser.I, t), 1), fmt(interp(st.ser.O, t), 1)) : T('Kolam terisi lewat pelimpah samping') };
    }
    if (j === 'tanggul') {
      const Q = interp(st.ser.Q, t); const y = kedalamanManning(Q); const h = st.ser.zDasar + y;
      const xs = g.g.map((p) => p[0]);
      const pun = puncakTanggul(); let W;
      if (h <= pun.z) W = [[pun.x0, -99], [pun.x0, h], [pun.x1, h], [pun.x1, -99]];
      else W = [[xs[0], h], [xs[xs.length - 1], h]];
      return { W, Q, tingkat: h, info: TF('Debit {0} m³/s, kedalaman air {1} m', fmt(Q, 1), fmt(y, 2)) };
    }
    if (j === 'floodway') {
      // pipa penuh bertekanan saat ada debit; garis tekanan sama dengan rumus Excel 09 Tabel A1: H(x) = z_r − h_kisi − k_f·Q²·x/L, dihitung pada debit saat itu
      const S = st.ser; const Q = interp(S.Q, t), Qs = interp(S.Qs, t), zr = interp(S.zr, t), P = interp(S.P, t); const alir = Q > 0.05;
      const zk = S.zkol ? interp(S.zkol.map((v) => (isFinite(v) ? v : S.zm)), t) : zr; // floodway baru: garis tekanan mulai dari muka kolam inlet
      const hgl = S.hglR ? (x) => S.hglR(x, Q, zk) : (x) => zr - S.hk * Math.pow(Q / S.Qd, 2) - S.kf * Q * Q * x / S.L;
      // tanpa debit: pipa hanya terisi air laut di ujung bawah (di bawah muka laut desain)
      const W = alir ? g.w.map((p) => p.slice()) : g.w.map(([x, z]) => [x, S.zl > zAt(g.s, x) + 0.01 ? Math.min(z, S.zl) : -99]); // di atas muka laut pipa kosong (tidak digambar)
      const ujung = S.L + 0.5; // pipa berakhir di rumah PLTMH (x = L), sesudahnya saluran buang terbuka
      // floodway baru: bila muka kolam inlet (kebutuhan tinggi tekan pada debit kecil) di bawah puncak dalam pipa, ruas atas mengalir tidak penuh
      // (udara masuk lewat mulut pipa, tekanan atmosfer, bukan negatif); garis tekanan dan tekanan terkecil hanya di ruas yang penuh bertekanan
      const penuh = !S.hglR || !alir || zk >= zAt(g.w, 0) - 0.01;
      const H = alir ? g.s.filter(([x]) => x <= ujung).map(([x]) => { const h = hgl(x); return [x, S.hglR && h < zAt(g.w, x) ? -99 : h]; }) : null;
      if (alir && !penuh) { // ruas tidak penuh: kedalaman relatif dari rumus Manning penampang kotak bujur sangkar, Q/Q_penuh = r·(r/(1+2r))^(2/3)/(1/3)^(2/3)
        const qr = Math.min(1, Q / S.Qd), f = (r) => r * Math.pow(r / (1 + 2 * r), 2 / 3) / Math.pow(1 / 3, 2 / 3);
        let lo = 0, hi = 1; for (let i = 0; i < 40; i++) { const m = (lo + hi) / 2; if (f(m) < qr) lo = m; else hi = m; }
        const rr = Math.max(0.08, (lo + hi) / 2);
        for (const p of W) { const x = p[0]; if (x <= ujung && hgl(x) < zAt(g.w, x)) { const zb = zAt(g.s, x); p[1] = zb + rr * (p[1] - zb); } }
      }
      let pmin = Infinity, xPenuh = NaN; if (alir) for (const [x, z] of (S.hglR ? g.w : g.a)) if (x <= ujung) { const p = hgl(x) - z; if (S.hglR && p < 0) continue; if (!isFinite(xPenuh)) xPenuh = x; pmin = Math.min(pmin, p); } // Excel revisi 1G: tinggi tekanan di puncak dalam
      if (alir && S.hglR && !isFinite(pmin)) pmin = 0;
      const info = alir ? TF('Debit sungai {0} m³/s, muka sungai +{1} m, debit floodway {2} m³/s, daya PLTMH {3} kW', fmt(Qs, 1), fmt(zr, 2), fmt(Q, 2), fmt(P, 0))
        : TF('Debit sungai {0} m³/s, muka sungai +{1} m masih di bawah mercu inlet +{2} m: floodway belum menerima air', fmt(Qs, 1), fmt(zr, 2), fmt(S.zm, 2));
      return { W, H, Q, Qs, zr, P, alir, pmin, penuh, xPenuh, tingkat: zr, info };
    }
  }
  function kedalamanManning(Q) {
    const S = st.ser; let y = 1;
    for (let i = 0; i < 40; i++) {
      const A = (S.B + S.m * y) * y, P = S.B + 2 * y * Math.sqrt(1 + S.m * S.m);
      const Qy = A / S.n * Math.pow(A / P, 2 / 3) * Math.sqrt(S.I);
      y *= Math.pow(Q / Math.max(Qy, 1e-6), 0.35);
    }
    return y;
  }
  function puncakTanggul() {
    const t = st.geo.L.t; const zmax = Math.max(...t.map((p) => p[1]));
    const idx = t.map((p, i) => (Math.abs(p[1] - zmax) < 1e-9 ? i : -1)).filter((i) => i >= 0);
    return { z: zmax, x0: t[idx[1]][0], x1: t[idx[idx.length - 2]][0] };
  }

  // ---------- persiapan bangunan ----------
  function siapkan(b) {
    pasang(b);
    st.geo = b.kolamBd ? geoKolamBd() : bacaGeo(b); window.__geo = st.geo;
    const j = b.jenis; const ser = {};
    if (b.qRow && j !== 'tanggul') {
      const kk = st.kala[b.id] || b.qDesain; const bentuk = hidrografBentuk(b.hid);
      const Qp = debitKala(b, kk); ser.Q = bentuk.map((f) => f * Qp); ser.Qd = debitKala(b, b.qDesain); ser.kunci = kk;
    }
    if (j === 'bendungan') {
      const kk = st.kala[b.id] || 'Q25'; Object.assign(ser, seriWaktu(b, kk)); ser.kunci = kk; st.lubR = b.seriR ? lubangRevisi(b) : null;
      const des = seriWaktu(b, b.seriKol ? 'Q1000' : 'Q25'); ser.Omax = Math.max(...des.O) || 1; if (des.Ol) ser.OlMax = Math.max(...des.Ol) || 1; // urugan: muka hilir panel 90 = kedalaman hilir Q1000
    }
    if (j === 'kolam') {
      ser.kunci = 'Q25';
      if (b.kolamBd) { const ks = kalaKolamBd(), kk = ks.includes(st.kala[b.id]) ? st.kala[b.id] : ks.includes('Q25') ? 'Q25' : ks[0]; const sB = kk ? seriKolamBd(kk) : null; if (sB) Object.assign(ser, sB); else ser.hStat = nBd(/^Kedalaman air normal kolam/); ser.kunci = kk || 'Q25'; ser.kalaAda = ks; }
      const ksR = b.kolamBd ? [] : kalaKolamR(b), kkR = ksR.includes(st.kala[b.id]) ? st.kala[b.id] : 'Q25', sR = ksR.length ? seriKolamR(b, kkR) : null;
      if (sR) { Object.assign(ser, sR); ser.kunci = kkR; ser.kalaAda = ksR; }
      else if (b.kolamBd) { /* sudah di atas */ }
      else if (b.seri) Object.assign(ser, seriWaktu(b, 'Q25'));
      else if (b.seriJudul) { const ks = kalaSeriJudul(b); const kk = ks.includes(st.kala[b.id]) ? st.kala[b.id] : 'Q25'; Object.assign(ser, seriJudul(b, kk)); ser.kunci = kk; ser.kalaAda = ks; }
      else ser.hStat = b.maStatis(book);
    }
    if (j === 'tanggul') {
      const c = b.kol; const s = '10_TANGGUL';
      ser.B = num(book.A(s, c + '29')); ser.m = num(book.A(s, c + '9')); ser.n = num(book.A(s, c + '31')); ser.I = num(book.A(s, c + '11'));
      ser.zDasar = Math.min(...st.geo.L.g.map((p) => p[1]));
      const kk = st.kala[b.id] || 'D';
      const Qp = kk === 'D' ? num(book.A(s, c + '20')) : debitKala(b, kk);
      ser.Q = hidrografBentuk(b.hid).map((f) => f * Qp); ser.kunci = kk; ser.Qp = Qp;
    }
    if (j === 'floodway') {
      // floodway pipa RCP bertekanan (Excel 09): data pipa dari langkah A sampai C, deret waktu dari Tabel E1 (tiap 15 menit, per kala ulang)
      const s = '09_FLOODWAY'; const G9 = window.WB[s];
      const nilai = (lab) => { const i = G9.findIndex((r) => r && typeof r[0] === 'string' && r[0].startsWith(lab)); return i >= 0 ? num(book.A(s, b.kol + (i + 1))) : NaN; };
      ser.L = nilai('Panjang pipa sampai rumah PLTMH'); ser.Lrute = nilai('Panjang rute'); ser.ztw = nilai('Muka air buri turbin'); ser.Qd = nilai('Debit desain floodway dan turbin'); ser.kf = nilai('Koefisien kehilangan pipa pada Q_d');
      ser.hk = nilai('Kehilangan tinggi kisi tersumbat'); ser.zm = nilai('Elevasi mercu inlet'); ser.zl = nilai('Muka laut desain');
      // untuk CFD floodway (potongan memanjang inlet dan melintang pipa)
      ser.zk = nilai('Elevasi lantai kolam masuk'); ser.zi = nilai('Elevasi dasar dalam pipa di inlet'); ser.D = nilai('Diameter dalam pipa RCP'); ser.tw = nilai('Tebal dinding pipa');
      ser.fD = nilai('Faktor gesek Darcy pada Q_d'); ser.alfa = nilai('Sudut kisi terhadap bidang datar'); ser.hr = nilai('Tinggi kisi basah'); ser.zg0 = nilai('Muka tanah di inlet');
      ser.I = nilai('Kemiringan rerata pipa'); ser.Hc = nilai('Tebal timbunan di atas puncak pipa');
      const ks = b.fwR && window.WB[SF] ? kalaFwRevisi() : kalaDeret(s, 'Q floodway'); const kk = ks.includes(st.kala[b.id]) ? st.kala[b.id] : 'Q25';
      if (!(b.fwR && window.WB[SF])) { ser.Q = bacaDeret(s, 'Q floodway ' + kk); ser.Qs = bacaDeret(s, 'Q sungai ' + kk); ser.zr = bacaDeret(s, 'muka sungai ' + kk); ser.P = bacaDeret(s, 'daya ' + kk + ' (kW)'); }
      if (isFinite(ser.L) && !(b.fwR && window.WB[SF])) { const G = st.geo.L, xL = ser.L + 1, zt = zAt(G.t, xL); for (const k of ['g', 's', 'w', 'a', 't']) { const A = G[k]; if (!A || A[A.length - 1][0] <= xL) continue; const i = A.findIndex((p) => p[0] > xL); if (i > 0 && A[i - 1][0] < xL) A.splice(i, 0, [xL, zt]); } }
      if (b.fwR && window.WB[SF]) pasangFwRevisi(ser, kk); // floodway baru: rute, profil dan deret dari Excel revisi
      ser.tPk = Math.max(...ser.Q) > 0.05 ? ser.Q.indexOf(Math.max(...ser.Q)) : ser.Qs.indexOf(Math.max(...ser.Qs)); if (!ser.kunci) { ser.kunci = kk; ser.kalaAda = ks; } // bila floodway tidak menerima air: saat puncak sungai
    }
    st.ser = ser;
    st.tepiDesain = b.kolamBd ? st.geo.kolamBd.zT : b.tepiZ ? b.tepiZ(book) : null;
    if (j === 'tanggul') st.tepiDesain = puncakTanggul().z;
    st.tgUtama = j === 'kolam' ? tinggiTanggulUtama(b) : null; // kolam: tanggul utama di atas mercu ruas pelimpah darurat
  }

  // ---------- gambar ----------
  const kan = $('kanvas'); let ctx = kan.getContext('2d');
  const graf = $('grafik'), gctx = graf.getContext('2d');
  const WARNA = {
    air: 'rgba(45,128,205,0.78)', beton: '#9aa1a8', batu: '#a39582', tanah: '#cdb48c', endapan: '#8b5a2b',
    urug: '#c2a878', udara: 'rgba(255,255,255,0.65)', tirai: '#6d7f94', drain: '#e3edf5', lempung: '#7a5a3a',
    cangkang: '#a59c8c', inti: '#8a6a45', filter: '#e6d39a', riprap: '#6f6a62', selimut: '#9a7a55'
  };
  const NAMA_LAPIS = { air: 'air', beton: 'beton', batu: 'pasangan batu', tanah: 'tanah', endapan: 'endapan sedimen', urug: 'timbunan tanah', udara: 'rongga udara', tirai: 'tirai injeksi semen', drain: 'lubang drainase fondasi dari galeri', lempung: 'parit halang (lempung dipadatkan)',
    cangkang: 'timbunan batu (cangkang)', inti: 'inti tanah kedap (lempung dipadatkan)', filter: 'filter pasir kerikil dan drainase selimut', riprap: 'riprap pelindung lereng hulu', selimut: 'selimut kedap hulu (lempung 1,5 m)' };
  let pola = {};
  function buatPola() {
    const mk = (w, h, f) => { const c = document.createElement('canvas'); c.width = w; c.height = h; f(c.getContext('2d')); return ctx.createPattern(c, 'repeat'); };
    pola.tanah = mk(14, 14, (c) => { c.fillStyle = WARNA.tanah; c.fillRect(0, 0, 14, 14); c.fillStyle = 'rgba(110,80,40,.35)'; c.fillRect(3, 4, 2, 2); c.fillRect(10, 10, 2, 1); c.fillRect(8, 2, 1, 1); });
    pola.batu = mk(20, 14, (c) => { c.fillStyle = WARNA.batu; c.fillRect(0, 0, 20, 14); c.strokeStyle = 'rgba(60,50,40,.45)'; c.lineWidth = 1; c.strokeRect(0.5, 0.5, 10, 6); c.strokeRect(10.5, 7.5, 9, 6); c.strokeRect(-4.5, 7.5, 9, 6); });
    pola.beton = mk(16, 16, (c) => { c.fillStyle = WARNA.beton; c.fillRect(0, 0, 16, 16); c.fillStyle = 'rgba(40,40,40,.25)'; c.fillRect(4, 5, 1, 1); c.fillRect(11, 12, 1.5, 1.5); c.fillRect(13, 3, 1, 1); });
    pola.tirai = mk(8, 8, (c) => { c.fillStyle = WARNA.tirai; c.fillRect(0, 0, 8, 8); c.strokeStyle = 'rgba(255,255,255,.45)'; c.lineWidth = 1; c.beginPath(); c.moveTo(0, 8); c.lineTo(8, 0); c.stroke(); });
    pola.drain = mk(8, 8, (c) => { c.fillStyle = WARNA.drain; c.fillRect(0, 0, 8, 8); c.fillStyle = '#4a7fb0'; c.beginPath(); c.arc(4, 4, 1.3, 0, 7); c.fill(); });
    pola.lempung = mk(10, 10, (c) => { c.fillStyle = WARNA.lempung; c.fillRect(0, 0, 10, 10); c.strokeStyle = 'rgba(0,0,0,.18)'; c.beginPath(); c.moveTo(0, 3); c.lineTo(10, 3); c.moveTo(0, 8); c.lineTo(10, 8); c.stroke(); });
    pola.endapan = mk(10, 10, (c) => { c.fillStyle = WARNA.endapan; c.fillRect(0, 0, 10, 10); c.fillStyle = 'rgba(255,230,180,.35)'; c.beginPath(); c.arc(3, 3, 1.4, 0, 7); c.arc(8, 7, 1.1, 0, 7); c.fill(); });
    pola.cangkang = mk(22, 18, (c) => { c.fillStyle = WARNA.cangkang; c.fillRect(0, 0, 22, 18); c.fillStyle = 'rgba(70,60,50,.35)'; c.beginPath(); c.ellipse(5, 5, 3.5, 2.6, 0.3, 0, 7); c.ellipse(15, 12, 4, 3, -0.4, 0, 7); c.ellipse(18, 3, 2.2, 1.6, 0, 0, 7); c.fill(); });
    pola.inti = mk(10, 10, (c) => { c.fillStyle = WARNA.inti; c.fillRect(0, 0, 10, 10); c.strokeStyle = 'rgba(0,0,0,.16)'; c.beginPath(); c.moveTo(0, 3); c.lineTo(10, 3); c.moveTo(0, 8); c.lineTo(10, 8); c.stroke(); });
    pola.selimut = mk(10, 10, (c) => { c.fillStyle = WARNA.selimut; c.fillRect(0, 0, 10, 10); c.strokeStyle = 'rgba(0,0,0,.18)'; c.beginPath(); c.moveTo(0, 5); c.lineTo(10, 5); c.stroke(); });
    pola.filter = mk(8, 8, (c) => { c.fillStyle = WARNA.filter; c.fillRect(0, 0, 8, 8); c.fillStyle = 'rgba(120,90,40,.4)'; c.fillRect(1, 2, 1, 1); c.fillRect(5, 5, 1.2, 1.2); c.fillRect(6, 1, 1, 1); });
    pola.riprap = mk(16, 12, (c) => { c.fillStyle = WARNA.riprap; c.fillRect(0, 0, 16, 12); c.strokeStyle = 'rgba(255,255,255,.35)'; c.lineWidth = 1; c.strokeRect(0.5, 0.5, 8, 5); c.strokeRect(8.5, 6.5, 7, 5); c.strokeRect(-3.5, 6.5, 7, 5); });
    pola.urug = mk(12, 12, (c) => { c.fillStyle = WARNA.urug; c.fillRect(0, 0, 12, 12); c.strokeStyle = 'rgba(90,70,40,.3)'; c.beginPath(); c.moveTo(0, 12); c.lineTo(12, 0); c.stroke(); });
  }
  let view = null;
  function aturUkuranCfd() { const r = window.devicePixelRatio || 1; const c = document.getElementById('kanvasCfd'); c.width = c.clientWidth * r; c.height = c.clientHeight * r; c.getContext('2d').setTransform(r, 0, 0, r, 0, 0); }
  function aturUkuran() {
    const r = window.devicePixelRatio || 1;
    for (const c of [kan, graf]) { const w = c.clientWidth, h = c.clientHeight; c.width = w * r; c.height = h * r; c.getContext('2d').setTransform(r, 0, 0, r, 0, 0); }
  }
  function hitungView(air) {
    if (st.b && st.b.jenis === 'mangrove') return; const L = st.geo.L; let x0 = Infinity, x1 = -Infinity, z0 = Infinity, z1 = -Infinity;
    for (const k in L) for (const [x, z] of L[k]) { x0 = Math.min(x0, x); x1 = Math.max(x1, x); if (z > -90) { z0 = Math.min(z0, z); z1 = Math.max(z1, z); } }
    if (st.tepiDesain !== null) z1 = Math.max(z1, st.tepiDesain + 3.2);
    z1 = Math.max(z1, (st.zAtasMaks || -99) + 0.5);
    if (st.b.jenis === 'floodway' && st.ser && st.ser.zr) z1 = Math.max(z1, Math.max(...st.ser.zr) + 4); // ruang untuk muka sungai di inlet dan labelnya
    { let zT = -Infinity; for (const nm in st.geo.putus || {}) if (/^(puncak tebing|puncak tanggul \()/.test(nm)) for (const q of st.geo.putus[nm]) if (q) zT = Math.max(zT, q[1]); // tebing eksisting: gambar dinaikkan seperlunya, paling banyak 50 %
      if (isFinite(zT)) z1 = Math.max(z1, Math.min(zT + 0.8, z1 + Math.max(3, 0.5 * (z1 - z0)))); }
    if (st.b.seriKol || st.b.seriR) z1 += (z1 - z0) * 0.16; // bendungan urugan: ruang di atas puncak untuk kotak keterangan
    z0 -= Math.max(1.2, (z1 - z0) * 0.12);
    const W = kan.clientWidth, H = kan.clientHeight; const pad = { l: 46, r: 14, t: 34, b: 28 };
    const sx = (W - pad.l - pad.r) / (x1 - x0); const sz = (H - pad.t - pad.b) / (z1 - z0);
    view = { x0, x1, z0, z1, W, H, pad, sx, sz, X: (x) => pad.l + (x - x0) * sx, Z: (z) => H - pad.b - (z - z0) * sz };
  }
  function pita(atas, bawah, gaya) {
    // isi daerah di antara garis atas dan garis bawah (bawah null = dasar gambar)
    const xs = new Set(); for (const p of atas) xs.add(p[0]); if (bawah) for (const p of bawah) xs.add(p[0]);
    const X = [...xs].sort((a, b) => a - b).filter((x) => x >= view.x0 - 1e-9 && x <= view.x1 + 1e-9);
    const top = [], bot = [];
    const bz = (x, s) => (bawah ? Math.max(view.z0, zAt(bawah, x, s)) : view.z0);
    for (const x of X) for (const s of ['l', 'r']) {
      const b0 = bz(x, s); let a = zAt(atas, x, s); if (a === null || a <= -90) a = b0; a = Math.max(a, b0);
      top.push([x, a]); bot.push([x, b0]);
    }
    ctx.beginPath();
    top.forEach(([x, z], i) => (i ? ctx.lineTo(view.X(x), view.Z(z)) : ctx.moveTo(view.X(x), view.Z(z))));
    for (let i = bot.length - 1; i >= 0; i--) ctx.lineTo(view.X(bot[i][0]), view.Z(bot[i][1]));
    ctx.closePath(); ctx.fillStyle = pola[gaya] || WARNA[gaya]; ctx.fill();
    if (gaya !== 'air' && gaya !== 'udara') { ctx.strokeStyle = 'rgba(0,0,0,.35)'; ctx.lineWidth = 1; ctx.stroke(); }
  }
  // lindungan hilir (riprap atau blok beton): bentuk dari garis 'r' di 90_BANTU_GAMBAR, ukuran dari blok gerusan tiap lembar
  function barisSimbol(sh, sim, kolA) { const g = window.WB[sh] || []; let r0 = -1; g.forEach((r, i) => { if (r && (kolA ? (typeof r[0] === 'string' && r[0].startsWith(sim)) : r[1] === sim)) r0 = i + 1; }); return r0; }
  function dataLindungan(b) {
    const L = st.geo.L; if (!L.r) return null;
    const rr = L.r.filter((p) => p[1] > -90); if (rr.length < 2) return null;
    const sh = KARTU[tipe(b)].lembar; const A = (r) => (r > 0 ? book.A(sh, b.kol + r) : null);
    const k17 = { La: 'C', Lb: 'D' }[b.id];
    const Lr = num(A(barisSimbol(sh, 'L_r')));
    let t = num(A(barisSimbol(sh, 't', false))), jenis = A(barisSimbol(sh, 'Jenis lindungan', true));
    if (k17) { t = num(book.A('17_ANALISIS_TAMBAHAN', k17 + '122')); jenis = book.A('17_ANALISIS_TAMBAHAN', k17 + '124'); }
    jenis = String(jenis || ''); const blok = /blok/i.test(jenis); const m = /([\d.,]+)\s*m\s*$/.exec(jenis); const sisi = m ? parseFloat(m[1].replace(',', '.')) : 0.6;
    const xe = rr[0][0], xr = rr[rr.length - 1][0], zb = rr[rr.length - 1][1], zs = rr[0][1];
    return { xe, xr, zs, zb, Lr: isFinite(Lr) ? Lr : xr - xe, t: isFinite(t) ? t : zb - zAt(L.g, xr - 0.01), blok, sisi, jenis };
  }
  function gambarLindungan(b) {
    const d = dataLindungan(b); if (!d) return null; const L = st.geo.L;
    const xs = new Set(); L.r.forEach((p) => { if (p[0] >= d.xe && p[0] <= d.xr) xs.add(p[0]); }); L.g.forEach((p) => { if (p[0] >= d.xe && p[0] <= d.xr) xs.add(p[0]); });
    const X = [...xs].sort((a, c) => a - c); const atas = [], bawah = [];
    for (const x of X) { for (const sd of ['l', 'r']) { const a = zAt(L.r, x, sd); const g = zAt(L.g, x, sd); if (a > -90) { atas.push([x, a]); bawah.push([x, Math.min(g, a)]); } } }
    if (atas.length < 2) return null;
    ctx.save(); ctx.beginPath(); ctx.rect(view.X(view.x0), view.Z(view.z1), view.X(view.x1) - view.X(view.x0), view.Z(view.z0) - view.Z(view.z1)); ctx.clip(); ctx.beginPath();
    atas.forEach(([x, z], i) => (i ? ctx.lineTo(view.X(x), view.Z(z)) : ctx.moveTo(view.X(x), view.Z(z))));
    for (let i = bawah.length - 1; i >= 0; i--) ctx.lineTo(view.X(bawah[i][0]), view.Z(bawah[i][1]));
    ctx.closePath(); ctx.fillStyle = d.blok ? '#a9adb2' : '#8d8577'; ctx.fill(); ctx.strokeStyle = 'rgba(0,0,0,.45)'; ctx.lineWidth = 1; ctx.stroke(); ctx.clip();
    const u = Math.max(4, Math.min(d.sisi, d.t) * view.sx * 0.95);
    const xa = view.X(d.xe), xb = view.X(d.xr), za = view.Z(Math.max(d.zb, d.zs) + 0.2), zc = view.Z(Math.min(d.zs, d.zb) - d.t - 0.5);
    let baris = 0;
    for (let y = za; y < zc + u; y += u, baris++) for (let x = xa - (baris % 2 ? u / 2 : 0); x < xb + u; x += u) {
      ctx.beginPath();
      if (d.blok) ctx.rect(x + 1, y + 1, u - 2, u - 2);
      else { const r = u * (0.38 + 0.1 * Math.sin(x * 7.3 + y * 3.1)); ctx.ellipse(x + u / 2, y + u / 2, r * 1.15, r * 0.85, (x + y) % 3, 0, 2 * Math.PI); }
      ctx.fillStyle = d.blok ? '#c2c6cb' : '#a39a8b'; ctx.fill(); ctx.strokeStyle = 'rgba(40,40,40,.55)'; ctx.stroke();
    }
    ctx.restore();
    return d;
  }
  // lubang drainase / suling suling: garis 'h' di 90_BANTU_GAMBAR (ruas tegak tiap lubang, dipisah −99)
  function gambarDrain() {
    const L = st.geo && st.geo.L; if (!L) return;
    if (L.kp) { // koperan (garis tepi 'kp', tiap ruas ditutup jadi bidang beton)
      let seg = []; const isi = () => { if (seg.length > 2) { ctx.beginPath(); seg.forEach(([x, z], i) => (i ? ctx.lineTo(view.X(x), view.Z(z)) : ctx.moveTo(view.X(x), view.Z(z)))); ctx.closePath(); ctx.fillStyle = pola.beton || WARNA.beton; ctx.fill(); ctx.strokeStyle = 'rgba(0,0,0,.45)'; ctx.lineWidth = 1; ctx.stroke(); } seg = []; };
      for (const p of L.kp) { if (p[1] <= -90) isi(); else seg.push(p); } isi();
    }
    if (L.h) {
      // lubang tegak (lantai peredam): lapisan filter terbalik di dasar lubang, tebal t_f dari lembar 19 langkah 1
      const seg = []; let a0 = null; for (const p of L.h) { if (p[1] <= -90) { a0 = null; continue; } if (a0) seg.push([a0, p]); a0 = p; }
      const tegak = seg.filter(([p, q]) => Math.abs(p[0] - q[0]) < 0.05 && Math.abs(p[1] - q[1]) > 0.3);
      if (tegak.length) {
        const p19 = PILIH19[st.b.id]; let tf = 0.5;
        if (p19 && window.WB[S19]) { const g = window.WB[S19]; let r1 = -1, kol = -1; for (let r = 0; r < g.length; r++) { const a = g[r] && String(g[r][0] || ''); if (/^LANGKAH 1 /.test(a)) { r1 = r; const hd = g[r + 1] || []; kol = hd.indexOf(p19[1]); } if (r1 >= 0 && r > r1 && g[r] && g[r][1] === 't_f') { const v = num(book.get(S19, r, kol)); if (isFinite(v)) tf = v; break; } } }
        const zb = Math.min(...tegak.map(([p, q]) => Math.min(p[1], q[1]))); const xa = Math.min(...tegak.map(([p]) => p[0])) - 0.6, xb = Math.max(...tegak.map(([p]) => p[0])) + 0.6;
        ctx.fillStyle = '#b9a98c'; ctx.fillRect(view.X(xa), view.Z(zb + tf), view.X(xb) - view.X(xa), view.Z(zb) - view.Z(zb + tf));
        ctx.fillStyle = 'rgba(90,80,60,.55)'; for (let x = xa + 0.15; x < xb; x += 0.35) for (let z = zb + 0.1; z < zb + tf; z += 0.2) { ctx.beginPath(); ctx.arc(view.X(x + (z * 7 % 0.2)), view.Z(z), 1.3, 0, 7); ctx.fill(); }
        ctx.strokeStyle = 'rgba(0,0,0,.4)'; ctx.lineWidth = 1; ctx.strokeRect(view.X(xa), view.Z(zb + tf), view.X(xb) - view.X(xa), view.Z(zb) - view.Z(zb + tf));
        teks(T('filter + lubang drainase'), xb + 0.3, zb + tf * 0.3, '#0b4f8a', 'left', 11);
      }
      garis(L.h, '#ffffff', 3.6); garis(L.h, '#0b4f8a', 1.8);
    }
  }
  function garis(line, warna, lebar, putus) {
    ctx.beginPath(); let mulai = false;
    for (const [x, z] of line) { if (z <= -90) { mulai = false; continue; } const X = view.X(x), Z = view.Z(z); if (!mulai) { ctx.moveTo(X, Z); mulai = true; } else ctx.lineTo(X, Z); }
    ctx.strokeStyle = warna; ctx.lineWidth = lebar; ctx.setLineDash(putus || []); ctx.stroke(); ctx.setLineDash([]);
  }
  let labelAdegan = []; // kotak label gambar utama, agar label ukuran tidak menumpuk
  // label di tempat pertama yang tidak menumpuk label lain (calon: [x, z, rata])
  function teksBebas(s, calon, warna, ukuran) {
    ctx.font = (ukuran || 12) + 'px Segoe UI, Arial'; const w = ctx.measureText(s).width;
    const kotak = ([x, z, rata]) => { const X0 = view.X(x), x0 = rata === 'center' ? X0 - w / 2 : rata === 'right' ? X0 - w : X0; return { x: x0 - 2, y: view.Z(z) - 12, w: w + 4, h: 15 }; };
    const tabrak = (k) => k.x < view.pad.l || k.x + k.w > view.W - view.pad.r || labelAdegan.some((o) => k.x < o.x + o.w && o.x < k.x + k.w && k.y < o.y + o.h && o.y < k.y + k.h);
    const c = calon.find((q) => !tabrak(kotak(q))) || calon[0]; teks(s, c[0], c[1], warna, c[2], ukuran);
  }
  function teks(s, x, z, warna, rata, ukuran) {
    ctx.font = (ukuran || 12) + 'px Segoe UI, Arial'; ctx.textAlign = rata || 'left'; ctx.fillStyle = warna || '#1d2733';
    { const w = ctx.measureText(s).width, X0 = view.X(x), x0 = rata === 'center' ? X0 - w / 2 : rata === 'right' ? X0 - w : X0; labelAdegan.push({ x: x0 - 2, y: view.Z(z) - 12, w: w + 4, h: 15, ul: [s, x, z, warna, rata, ukuran] }); }
    ctx.lineWidth = 3; ctx.strokeStyle = 'rgba(255,255,255,.85)'; ctx.strokeText(s, view.X(x), view.Z(z)); ctx.fillText(s, view.X(x), view.Z(z));
  }

  // partikel aliran
  let partikel = [];
  function isiPartikel() { partikel = []; for (let i = 0; i < 160; i++) partikel.push({ x: Math.random(), f: 0.1 + 0.8 * Math.random(), u: 0.6 + 0.8 * Math.random() }); }
  // lubang dasar bendungan: menembus tubuh dari muka hulu sampai muka hilir pada elevasi lubang
  function lubangDari(z0, z1) {
    const s = st.geo.L.s; const xa = s[0][0], xb = s[s.length - 1][0]; let x0 = null, x1 = null, xAtas = null, xAkhir = null;
    for (let k = 0; k <= 1600; k++) { const x = xa + (xb - xa) * k / 1600; const top = zAt(s, x); if (top >= z0 + 0.05) { if (x0 === null) x0 = x; x1 = x; if (top >= z1) { if (xAtas === null) xAtas = x; xAkhir = x; } } else if (x0 !== null) break; }
    if (x0 === null) { x0 = s[1][0]; x1 = x0 + 6; xAtas = x1; }
    // kaki muka hilir: titik terendah kolam olak sesudah lubang
    let xKaki = x1, zMin = 1e9; for (const [x, z] of s) if (x > x1 && x < x1 + 40 && z < zMin - 1e-6) { zMin = z; xKaki = x; }
    return { x0, x1, xAtas: xAtas || x0, xAkhir: xAkhir || x1, z0, z1, xKaki };
  }
  // muka air rapat: menempel pada muka bangunan saat air terjun, ditambah riak yang bergerak
  let airTampil = null;
  function infoTempel(W) {
    const L = st.geo.L; let xc1 = null, xToe = null;
    const zc = Math.max(...L.s.map((p) => p[1])); L.s.forEach((p) => { if (Math.abs(p[1] - zc) < 1e-9) xc1 = p[0]; });
    const v = W.filter((p) => p[0] > xc1 && p[1] > -90); let m = Infinity;
    for (const p of v) { const d = p[1] - bawahAir(p[0]); if (p[1] < m - 1e-9) { m = p[1]; xToe = p[0]; } else if (d > 0.05 && xToe !== null) break; }
    const dC = xc1 !== null ? zAt(W, xc1, 'r') - bawahAir(xc1) : 0, dT = xToe !== null ? zAt(W, xToe, 'r') - bawahAir(xToe) : 0;
    return { xc1, xToe, dC, dT };
  }
  function tempel(I, x, top, base) { if (I.xc1 !== null && I.xToe !== null && x > I.xc1 && x < I.xToe) { const f = (x - I.xc1) / (I.xToe - I.xc1); return Math.min(top, base + Math.max(0.05, I.dC + (I.dT - I.dC) * f)); } return top; }
  function rapat(air, dt) {
    const b = st.b, j = b.jenis, W = air.W, L = st.geo.L; const n = 420; const out = [];
    const terjun = (j === 'bendung' || j === 'sabo' || j === 'checkdam') && b.tipe !== 'bendungGerak';
    let xc1 = null, xToe = null;
    if (terjun) {
      const zc = Math.max(...L.s.map((p) => p[1])); L.s.forEach((p) => { if (Math.abs(p[1] - zc) < 1e-9) xc1 = p[0]; });
      const v = W.filter((p) => p[0] > xc1 && p[1] > -90); let m = Infinity;
      for (const p of v) { const d = p[1] - bawahAir(p[0]); if (p[1] < m - 1e-9) { m = p[1]; xToe = p[0]; } else if (d > 0.05 && xToe !== null) break; }
    }
    const dC = xc1 !== null ? zAt(W, xc1, 'r') - bawahAir(xc1) : 0, dT = xToe !== null ? zAt(W, xToe, 'r') - bawahAir(xToe) : 0;
    const arah = st.arah || 1; const fase = perf / 1000;
    let xMuka = null; if (j === 'bendungan') { const hh = air.tingkat; const s0 = L.s; for (let x = s0[1][0] - 0.5; x < s0[1][0] + 30; x += 0.02) if (zAt(s0, x) >= hh) { xMuka = x; break; } }
    for (let k = 0; k <= n; k++) {
      const x = view.x0 + (view.x1 - view.x0) * k / n;
      if (j === 'floodway') { const zs = zAt(L.s, x), zw = zAt(L.w, x), zl = st.ser.zl; out.push([x, air.alir ? (air.penuh === false ? Math.min(zw, zAt(W, x)) : zw) : zl > zs + 0.01 ? Math.min(zw, zl) : -99]); continue; } // pipa penuh, atau kosong kecuali ujung di bawah muka laut
      let top = zAt(W, x, 'r'); if (xMuka !== null && x <= xMuka) top = air.tingkat;
      if (j === 'bendungan' && st.lubang && x > st.lubang.x1 && (air.O || 0) > 0.01) { // kolam olak selalu penuh sampai ambang, lalu air mengalir terus ke hilir
        const kO = Math.min(1, air.O / Math.max(1, st.ser.Omax)); const dmin = 0.15 + 0.6 * Math.pow(kO, 2 / 3); const xk = st.lubang.xKaki;
        const zAmbang = x > xk ? Math.max(...L.s.filter((p) => p[0] > xk && p[0] >= x - 0.01).map((p) => p[1]).concat([-99])) : -99;
        top = Math.max(top, Math.max(bawahAir(x), Math.min(zAmbang, 0)) + dmin);
      }
      if (j === 'bendungan' && xMuka !== null && x > xMuka && top > -90 && top < bawahAir(x) + 0.03) { out.push([x, -99]); continue; } if (top === null || top <= -90) { out.push([x, -99]); continue; }
      const base = bawahAir(x); if (j === 'floodway') { out.push([x, top]); continue; } if (j === 'kolam' || j === 'tanggul') { if (top < base - 0.005) { out.push([x, -99]); continue; } out.push([x, top + (top > base + 0.1 ? 0.025 * Math.sin(x * 1.7 - fase * 2.2 * arah) : 0)]); continue; }
      if (terjun && xc1 !== null && xToe !== null && x > xc1 && x < xToe) { const f = (x - xc1) / (xToe - xc1); top = Math.min(top, base + Math.max(0.05, dC + (dT - dC) * f)); }
      const d = top - base;
      if (d > 0.05) {
        const loncat = terjun && xToe !== null && x >= xToe && x < xToe + 12 ? 1 : 0;
        const amp = Math.min(0.09, 0.035 * d) * (1 + 1.6 * loncat);
        top += amp * Math.sin(x * 2.3 - fase * 3.1 * arah) + 0.5 * amp * Math.sin(x * 5.9 + fase * 2.3 * arah);
        top = Math.max(top, base + 0.02);
      }
      out.push([x, top]);
    }
    // pancaran jatuh (nappe): muka air turun mengikuti lintasan parabola, tidak patah tegak di tepi mercu
    // bendung gerak dengan pintu diangkat penuh: air tidak ditahan daun pintu, jadi muka air juga turun melengkung
    if (terjun || (b.tipe === 'bendungGerak' && st.bukaPintu && st.bukaPintu.Q >= st.bukaPintu.Qa)) {
      const dx = (view.x1 - view.x0) / n; let laju = 0, perc = 0;
      for (let k = 1; k < out.length; k++) {
        const prev = out[k - 1][1], tgt = out[k][1]; if (prev <= -90 || tgt <= -90) { laju = 0; continue; }
        if (tgt < prev - laju - 1e-3) {
          if (laju === 0) { const dd = Math.max(0.3, prev - bawahAir(out[k - 1][0])); perc = dx * dx / (1.3 * dd); }
          laju += perc; out[k][1] = Math.max(tgt, prev - laju);
        } else laju = Math.max(0, Math.min(laju, prev - tgt));
      }
      // tepi atas pancaran dibulatkan sedikit (rata rata 5 titik di daerah turun)
      const sm = out.map((p) => p[1]);
      for (let k = 2; k < out.length - 2; k++) { if ([-2, -1, 0, 1, 2].some((d) => sm[k + d] <= -90)) continue; if (sm[k - 2] - sm[k + 2] > 0.05) out[k][1] = Math.max(bawahAir(out[k][0]) + 0.02, (sm[k - 2] + sm[k - 1] + sm[k] + sm[k + 1] + sm[k + 2]) / 5); }
    }
    // perubahan mulus (saat ukuran, banjir atau waktu berubah mendadak)
    if (airTampil && airTampil.id === b.id && airTampil.W.length === out.length) {
      const a = dt > 0 ? Math.min(1, dt / 140) : 0;
      for (let k = 0; k < out.length; k++) { const p = airTampil.W[k][1], q = out[k][1]; out[k][1] = (p <= -90 || q <= -90) ? q : p + (q - p) * a; }
      if (dt === 0) out.forEach((p, k) => { p[1] = airTampil.W[k][1] <= -90 ? p[1] : airTampil.W[k][1]; });
    }
    airTampil = { id: b.id, W: out.map((p) => [p[0], p[1]]) };
    return out;
  }
  function bawahAir(x) {
    const L = st.geo.L; const j = st.b.jenis;
    if (j === 'kolam' || j === 'tanggul') return Math.max(zAt(L.g, x), L.t ? zAt(L.t, x) : -99);
    if (j === 'floodway') return zAt(L.s, x);
    return Math.max(zAt(L.s, x), L.e ? Math.max(-99, zAt(L.e, x)) : -99);
  }
  // bendungan: air waduk mengalir menuju lubang dasar, melewati lubang, lalu keluar ke kolam olak
  let pBdn = [];
  // semburan air dari mulut lubang menuruni muka hilir sampai kolam olak
  let faseSembur = 0;
  // lintasan pancaran keluar lubang dasar: parabola jatuh bebas dari ujung lubang sampai menyentuh air kolam olak atau dasar
  const Oj = (air) => (air.Ol !== undefined ? air.Ol : air.O); // debit lewat lubang (revisi: lubang air baku saja, banjir lewat pelimpah)
  function kuatLubang(O) { return st.ser.Ol ? (O || 0) / Math.max(1e-6, st.ser.OlMax || 1) : (O || 0) / Math.max(1, st.ser.Omax); }
  function lintasanJet(lub, O, airW) {
    // pancaran keluar lubang: lepas dari muka hilir pada tinggi z0 + t, lalu jatuh parabola halus sampai muka air hilir
    const kuat = Math.max(0.15, Math.min(1, kuatLubang(O))); const tb = lub.z1 - lub.z0;
    const t = Math.max(0.35, Math.min(tb, tb * (0.4 + 0.6 * kuat))); const v = 3 + 5 * kuat; const k = 9.81 / (2 * v * v);
    const S0 = st.geo.L.s; const zt0 = lub.z0 + t;
    const film0 = Math.max(0.2, Math.min(0.5, 0.25 * t)); let xs = lub.x1; for (let x = lub.xAkhir; x <= lub.x1; x += 0.05) if (zAt(S0, x) <= zt0 - film0) { xs = x; break; }
    const pts = []; const film = Math.max(0.2, Math.min(0.5, 0.25 * t)); let zt = zt0, w = 0; const g = 9.81, dxs = 0.1;
    for (let n = 0; n <= 600; n++) {
      const x = xs + n * dxs; const base = bawahAir(x); const tail = airW ? zAt(airW, x, 'r') : -99;
      if (n > 0) { const dt = dxs / v; const zn = zt - (w + 0.5 * g * dt) * dt; w += g * dt; if (zn < base + film) { w = Math.max(0, (zt - (base + film)) / dt); zt = base + film; } else zt = zn; }
      if (n > 3 && zt <= Math.max(tail, base + 0.05)) { const zz = Math.max(tail, base + 0.02); pts.push([x, Math.max(base, zz - 0.3), zz]); break; }
      // dasar pancaran: menempel muka bangunan (tanpa rongga); di atas air hilir turun sampai muka air hilir
      pts.push([x, Math.max(base, Math.min(zt - Math.max(film, 0.5), tail > -90 ? tail : base)), zt]);
    }
    return { pts, t, kuat, xs };
  }
  function semburan(air, lub) {
    const S0 = st.geo.L.s; const J = lintasanJet(lub, Oj(air), air.W);
    const xs = [], top = [], bot = [];
    for (const [x, zb, zt] of J.pts) { xs.push(x); bot.push(zb); top.push(zt); }
    ctx.beginPath(); xs.forEach((x, i) => (i ? ctx.lineTo(view.X(x), view.Z(top[i])) : ctx.moveTo(view.X(x), view.Z(top[i]))));
    for (let i = xs.length - 1; i >= 0; i--) ctx.lineTo(view.X(xs[i]), view.Z(bot[i]));
    ctx.closePath(); ctx.fillStyle = 'rgba(30,110,190,0.95)'; ctx.fill();
    faseSembur += 0.06 * (st.arah || 1) * (st.main ? 1 : 0.3) * Math.min(4, (perf - (st.perfSembur || perf)) / 16.7 || 1); st.perfSembur = perf;
    ctx.save(); ctx.clip(); ctx.strokeStyle = 'rgba(255,255,255,0.75)'; ctx.lineWidth = 1.4;
    for (let j = 0; j < 3; j++) { const o = (j + 0.5) / 3; ctx.beginPath(); ctx.setLineDash([10, 9]); ctx.lineDashOffset = -faseSembur * 40 * (1 + j * 0.2);
      xs.forEach((x, i) => { const z = bot[i] + (top[i] - bot[i]) * o; i ? ctx.lineTo(view.X(x), view.Z(z)) : ctx.moveTo(view.X(x), view.Z(z)); }); ctx.stroke(); }
    ctx.setLineDash([]); ctx.restore();
    // buih di titik jatuh
    const e = J.pts[J.pts.length - 1]; if (e) for (let q = 0; q < 10; q++) { const ph = perf / 700 + acakT(q, 1) * 6.28; ctx.fillStyle = 'rgba(255,255,255,' + (0.4 + 0.4 * (0.5 + 0.5 * Math.sin(ph * 1.3))) + ')'; ctx.beginPath(); ctx.arc(view.X(e[0] + (acakT(q, 2) - 0.3) * 1.5 + 0.3 * Math.sin(ph)), view.Z(e[1] + 0.4 * (0.5 + 0.5 * Math.sin(ph * 0.9 + q))), 1.5 + 2.5 * (0.5 + 0.5 * Math.sin(ph * 0.7 + 2 * q)), 0, 7); ctx.fill(); }
  }
  function partikelBendungan(air, dt) {
    const lub = st.lubang; const h = air.tingkat; const arah = st.arah || 1;
    const zm = (lub.z0 + lub.z1) / 2, tb = lub.z1 - lub.z0;
    const kuat = Math.max(0.08, Math.min(1.5, kuatLubang(Oj(air))));
    if (h <= lub.z0 + 0.05 || !(Oj(air) > 0.01)) { pBdn = []; return; }
    if (pBdn.length < 150) for (let i = pBdn.length; i < 150; i++) pBdn.push(baruBdn(h));
    const zHulu = (x) => zAt(st.geo.L.s, x);
    // pancaran keluar lubang: panah mengikuti lintasan yang sama dengan semburan (meluncur di muka hilir sampai kolam olak)
    const J = lintasanJet(lub, Oj(air), air.W); const JP = J.pts; const xJ1 = JP.length ? JP[JP.length - 1][0] : lub.x1;
    const diJet = (x) => { for (let q = 1; q < JP.length; q++) if (x <= JP[q][0]) { const a = (x - JP[q - 1][0]) / Math.max(1e-6, JP[q][0] - JP[q - 1][0]); const zb = JP[q - 1][1] + (JP[q][1] - JP[q - 1][1]) * a, zt = JP[q - 1][2] + (JP[q][2] - JP[q - 1][2]) * a; return { zb, zt, m: (JP[q][2] - JP[q - 1][2]) / Math.max(1e-6, JP[q][0] - JP[q - 1][0]) }; } return null; };
    ctx.lineWidth = 1.6;
    for (const p of pBdn) {
      let vx, vz; const jt = JP.length && p.x >= J.xs && p.x <= xJ1 ? diJet(p.x) : null;
      if (jt) { // di dalam pancaran: posisi tegak tetap pada fraksi o dari tebal pancaran, arah sejajar lereng pancaran
        p.z = jt.zb + (0.15 + 0.7 * p.o) * Math.max(0.05, jt.zt - jt.zb); vx = kuat * 9; vz = jt.m * vx;
      } else if (p.x < lub.x0) { // di waduk: menuju mulut lubang, makin dekat makin cepat
        const dx = lub.x0 - p.x, dz = zm + (p.o - 0.5) * tb * 0.8 - p.z; const r = Math.max(0.6, Math.hypot(dx, dz));
        const v = kuat * 14 / r; vx = v * dx / r; vz = v * dz / r;
      } else if (p.x <= Math.min(lub.x1, J.xs)) { vx = kuat * 9; vz = 0; p.z += (zm + (p.o - 0.5) * tb * 0.8 - p.z) * 0.2; }
      else { // keluar lubang: menempel muka hilir lalu masuk kolam olak
        const top = zAt(air.W, p.x, 'r'); const base = bawahAir(p.x);
        vx = kuat * 7; const tujuan = top > base + 0.05 ? base + p.o * (top - base) : base + 0.1; vz = Math.max(-vx * 0.6, Math.min(vx * 0.6, (tujuan - p.z) * 3)); // naik turun landai ke kedalaman tujuan, tidak meloncat
      }
      const k = dt * 0.001 * arah * 1.3;
      const X0 = view.X(p.x), Z0 = view.Z(p.z);
      p.x += vx * k; p.z += vz * k;
      const panjang = Math.min(16, 2 + Math.hypot(vx, vz) * 0.9);
      ctx.strokeStyle = 'rgba(255,255,255,' + (p.x >= lub.x0 && p.x <= lub.x1 ? 0.95 : 0.8) + ')';
      const ang = Math.atan2(-(vz) * view.sz, vx * view.sx);
      glif(X0, Z0, arah < 0 ? ang + Math.PI : ang, panjang);
      if (p.x > view.x1 || p.x < view.x0 || (p.x < lub.x0 && p.z > h) || p.z < zHulu(p.x) - 0.2 && p.x < lub.x0) Object.assign(p, baruBdn(h, arah < 0));
    }
  }
  function baruBdn(h, mundur) {
    const lub = st.lubang; const g = st.geo.L.s;
    if (mundur) return { x: lub.x1 + 2 + Math.random() * 20, z: lub.z0, o: Math.random() };
    const x = view.x0 + Math.random() * (lub.x0 - view.x0 - 0.5); const zb = zAt(g, x);
    return { x, z: zb + Math.random() * Math.max(0.1, h - zb), o: Math.random() };
  }
  // panah kecil penunjuk arah aliran (kepala di depan, searah gerak)
  function glif(X, Z, ang, len) {
    const c = Math.cos(ang), sn = Math.sin(ang), hx = X, hz = Z, tx = X - c * len, tz = Z - sn * len, k = Math.min(5, 2.5 + len * 0.25);
    ctx.beginPath(); ctx.moveTo(tx, tz); ctx.lineTo(hx, hz); ctx.moveTo(hx, hz); ctx.lineTo(hx - k * Math.cos(ang - 0.5), hz - k * Math.sin(ang - 0.5)); ctx.moveTo(hx, hz); ctx.lineTo(hx - k * Math.cos(ang + 0.5), hz - k * Math.sin(ang + 0.5)); ctx.stroke();
  }
  // panah besar debit masuk dan keluar dengan label
  // ---------- pelimpah bendungan urugan (potongan memanjang di tumpuan): bentuk dari lembar 25 blok F, debit pelimpah dari Excel desain akhir lembar 03 ----------
  function bagDam(b) { return (st.bagDam || {})[b.id] || 'pl'; } // bawaan: tubuh bendungan dan pelimpah dalam satu animasi
  function isiBagianDam() {
    const b = st.b, ada = b.jenis === 'bendungan'; $('kotakBagianDam').hidden = !ada; if (!ada) return;
    const box = $('pilihBagianDam'); box.innerHTML = ''; const aktif = bagDam(b);
    [['pl', 'Bendungan dan pelimpah', 'satu animasi: banjir lewat pelimpah, tubuh bendungan di belakangnya'], ['tb', 'Detail tubuh bendungan', b.seriKol ? 'potongan melintang timbunan' : 'potongan bagian bukan pelimpah']].forEach(([k, t, ket]) => {
      const bt = document.createElement('button'); bt.innerHTML = '<b>' + T(t) + '</b><span class="kecil">' + T(ket) + '</span>'; if (k === aktif) bt.classList.add('aktif');
      bt.onclick = () => { st.bagDam = st.bagDam || {}; st.bagDam[b.id] = k; st.partBag = []; isiBagianDam(); if (k === 'tb') { hitungView(); legenda(); $('pGambar').textContent = T(JENIS[tipe(b)].gambar); } gambar(0); sibuk('Menyiapkan CFD…', cfdSiapkan); }; // CFD ikut bagian: pelimpah atau tubuh
      box.appendChild(bt);
    });
  }
  function t25(b, lab) { const g = window.WB[S25] || []; const r = g.findIndex((x) => x && typeof x[0] === 'string' && x[0].startsWith(lab)) + 1; return r > 0 ? String(book.A(S25, b.kol + r)) : ''; }
  function geoPelimpah(b) {
    const N = (l) => n25(b, l), hs = N('Mercu pelimpah ogee di atas dasar'), P = N('Tinggi ogee dari lantai saluran pengarah'), Hd = Math.max(0.5, N('Tinggi tekan desain profil WES') || 0.5);
    const Ds = Math.max(0, N('Penurunan lantai kolam di bawah dasar sungai') || 0), Lk = Math.max(5, N('Panjang kolam olak') || 20), B = Math.max(1, N('Lebar pelimpah ogee') || 1), Cw = N('Koefisien pelimpah') || 2.1, Hw = N('Tinggi dinding peluncur');
    const cel = celahRevisi(b), za = cel ? hs - cel.dz : hs; // ambang aliran pada potongan ini: celah setinggi MAN (Excel desain akhir lembar 03) atau mercu pelimpah
    const P3 = cel ? r03(b, /^Tinggi ogee di celah dari lantai pengarah/) : NaN; // Excel desain akhir lembar 03 langkah 3I: lantai pengarah rata z_a = MAN − P
    const zA = isFinite(P3) ? za - P3 : Math.min(hs - (isFinite(P) ? P : 3), za); // tanpa 3I: P di bawah mercu (lembar 25), paling tinggi setinggi ambang celah
    const K = 2 * Math.pow(Hd, 0.85), og = (x) => Math.pow(Math.max(0, x), 1.85) / K; // profil hilir WES x^1,85 = 2·H_d^0,85·y (lembar 25 blok F)
    const xt = Hd * Math.pow(1 / 1.85, 1 / 0.85), yt = og(xt), zch = (x) => za - yt - (x - xt) / 2; // singgung lereng peluncur 1 : 2
    const xToe = xt + 2 * (za - yt + Ds), xKo = xToe + Lk, xAk = xKo + Math.max(1, Ds); // kaki peluncur, ujung kolam olak, ambang akhir
    let xm = xt; if (cel) { let a = 0, c = xToe; for (let k = 0; k < 50; k++) { const m = (a + c) / 2; if (hs - og(m) > zch(m)) a = m; else c = m; } xm = (a + c) / 2; } // mercu utama bertemu lantai peluncur
    const zf = (x) => (x < 0 ? zA : x < xt ? za - og(x) : x < xToe ? zch(x) : x < xKo ? -Ds : x < xAk ? -Ds + (x - xKo) * Ds / Math.max(1e-6, xAk - xKo) : 0);
    return { hs, Hd, Ds, Lk, B, Cw, Hw, cel, za, zA, og, xt, xToe, xKo, xAk, xm, zf, tipeKo: t25(b, 'Tipe kolam olak') };
  }
  const S05 = '05_BENDUNGAN_LATUPPA', baris05 = {};
  function n05(b, lab) { if (!(lab in baris05)) { const g = window.WB[S05] || []; baris05[lab] = g.findIndex((r) => r && typeof r[0] === 'string' && r[0].startsWith(lab)) + 1; } const r = baris05[lab]; return r > 0 ? num(book.A(S05, b.kol + r)) : NaN; }
  function t05(b, lab) { const g = window.WB[S05] || []; const r = g.findIndex((x) => x && typeof x[0] === 'string' && x[0].startsWith(lab)) + 1; return r > 0 ? String(book.A(S05, b.kol + r)) : ''; }
  function geoPelimpahBeton(b) { // pelimpah di tubuh bendungan beton: mercu WES, muka hilir 1 : m_d, kolam olak, fondasi d_f (lembar 05 langkah 1, 4, 5; lebar dan mercu dari Excel desain akhir lembar 03 bila ada)
    const N = (l) => n05(b, l), r3 = (re) => (b.seriR ? r03(b, re) : NaN);
    const hs = isFinite(r3(/^Tinggi mercu pelimpah di atas dasar/)) ? r3(/^Tinggi mercu pelimpah di atas dasar/) : N('Mercu pelimpah di atas dasar');
    const B = isFinite(r3(/^Lebar pelimpah/)) ? r3(/^Lebar pelimpah/) : N('Lebar pelimpah'), Cw = (isFinite(r3(/^Koefisien debit pelimpah/)) ? r3(/^Koefisien debit pelimpah/) : N('Koefisien pelimpah')) || 2.1;
    const Hd = Math.max(0.5, N('Tinggi tekan rencana mercu') || 0.5), Lk = Math.max(5, N('Panjang kolam') || 20), Ds = Math.max(0, N('Penurunan lantai kolam') || 0), I = N('Kemiringan alur hilir') || 0.11;
    const mu = Math.max(0, N('Kemiringan muka hulu') || 0), md = Math.max(0.3, N('Kemiringan muka hilir') || 0.8), df = Math.max(0, N('Kedalaman fondasi di bawah dasar sungai') || 0);
    const a = 0.282 * Hd, bE = 0.126 * Hd, xu = (z) => -a - mu * (hs - bE - z); // muka hulu dan kuadran hulu mercu (elips WES a = 0,282 H_d, b = 0,126 H_d)
    const K = 2 * Math.pow(Hd, 0.85), og = (x) => Math.pow(Math.max(0, x), 1.85) / K; // profil hilir WES x^1,85 = 2·H_d^0,85·y (lembar 05 langkah 4)
    const xt = Hd * Math.pow(2 / (1.85 * md), 1 / 0.85), yt = og(xt), xToe = xt + md * (hs - yt + Ds), xKo = xToe + Lk, xAk = xKo + Math.max(1.5, Ds), ts = 1.5; // singgung muka hilir 1 : m_d
    const zf = (x) => (x < xu(0) ? 0 : x < -a ? hs - bE - (xu(0) > -a ? 0 : (-a - x) / Math.max(1e-6, mu)) : x < 0 ? hs - bE + bE * Math.sqrt(Math.max(0, 1 - (x / a) * (x / a))) : x < xt ? hs - og(x) : x < xToe ? hs - yt - (x - xt) / md : x < xKo ? -Ds : x < xAk ? -Ds + (x - xKo) * Ds / Math.max(1e-6, xAk - xKo) : 0);
    const badan = [[xu(-df), -df], [-a, hs - bE]]; for (let k = 1; k <= 16; k++) { const th = Math.PI / 2 * k / 16; badan.push([-a * Math.cos(th), hs - bE + bE * Math.sin(th)]); }
    for (let k = 1; k <= 24; k++) { const x = xt * k / 24; badan.push([x, hs - og(x)]); }
    badan.push([xToe, -Ds], [xKo, -Ds], [xAk, 0], [xAk, -Ds - ts], [xToe, -Ds - ts], [xToe, -df]);
    return { beton: true, hs, Hd, Ds, Lk, B, Cw, Hw: NaN, cel: null, za: hs, zA: 0, og, xt, xToe, xKo, xAk, xm: xt, x0m: xToe - md * Ds, zf, md, df, badan, xu0: xu(0), xuF: xu(-df), ts, tipeKo: t05(b, 'Tipe kolam olak'), tw: (O) => Math.max(0.05, Math.pow(0.045 * O / B / Math.sqrt(I), 0.6)) }; // air hilir: rumus lembar 05 'Kedalaman air hilir (Manning, n 0,045, lebar B)'
  }
  function siluetDam(b, G) { // tubuh bendungan dari garis gambar Excel (st.geo.L: s atas, g bawah), digeser ke koordinat potongan pelimpah
    const L = st.geo && st.geo.L; if (!L || !L.s || !L.g) return null; const xs = L.s.map((p) => p[0]), xa = Math.min(...xs), xb = Math.max(...xs), n = 500, isi = [];
    for (let k = 0; k <= n; k++) { const x = xa + (xb - xa) * k / n, zs = zAt(L.s, x), zg = zAt(L.g, x); if (zs > zg + 0.05 && zs > 0.05) isi.push([x, zs, zg]); }
    if (isi.length < 3) return null; const zTop = Math.max(...isi.map((p) => p[1])), pc = isi.filter((p) => p[1] >= zTop - 0.05), xAs = (pc[0][0] + pc[pc.length - 1][0]) / 2;
    const dx = G.beton ? G.badan[0][0] - isi[0][0] : -xAs; // beton: muka hulu berimpit (pelimpah di tubuh); urugan: as bendungan segaris ambang pelimpah di tumpuan
    const poly = isi.map((p) => [p[0] + dx, p[1]]).concat(isi.slice().reverse().map((p) => [p[0] + dx, Math.max(p[2], G.beton ? -G.df : -3)]));
    return { poly, atas: isi.map((p) => [p[0] + dx, p[1]]), zTop, xAs: xAs + dx, xmin: isi[0][0] + dx, xmax: isi[isi.length - 1][0] + dx, xc0: pc[0][0] + dx, xc1: pc[pc.length - 1][0] + dx };
  }
  function gambarPelimpahUrugan(dt, air) {
    const b = st.b, S = st.ser, G = b.seriKol ? geoPelimpah(b) : geoPelimpahBeton(b); if (!isFinite(G.hs) || !isFinite(G.xToe)) return false;
    const W = kan.clientWidth, H = kan.clientHeight; ctx.clearRect(0, 0, W, H); labelAdegan = [];
    const lang = ctx.createLinearGradient(0, 0, 0, H); lang.addColorStop(0, '#dcecf9'); lang.addColorStop(1, '#f4f8fb'); ctx.fillStyle = lang; ctx.fillRect(0, 0, W, H);
    const h = air.tingkat, O = Math.max(0, air.O || 0), g = 9.81, Os = S.Os ? Math.max(0, interp(S.Os, st.t)) : G.beton ? Math.min(O, G.Cw * G.B * Math.pow(Math.max(0, h - G.hs), 1.5)) : O; // H 10: debit pelimpah = C·B·(h − h_s)^1,5 (lembar 05), sisa keluar lewat lubang
    const nR = n25(b, 'Manning alur sungai'), BR = n25(b, 'Lebar alur sungai hilir'), SR = n25(b, 'Kemiringan dasar sungai hilir');
    const zt = G.tw ? G.tw(O) : Math.max(0.05, Math.pow(nR * O / BR / Math.sqrt(SR), 0.6)); // kedalaman air hilir, rumus lembar 25 'Kedalaman air hilir' (beton: lembar 05)
    const alir = Os > 0.05 && h > G.za + 0.005, cel = G.cel;
    const Oc = !alir ? 0 : cel ? (h > G.hs ? Math.min(Os, G.Cw * cel.bc * Math.pow(h - G.za, 1.5)) : Os) : Os, Om = Math.max(0, Os - Oc); // pembagian celah dan mercu utama, C dari lembar 25
    const qs = cel ? Oc / cel.bc : Os / G.B, qc = Os / G.B, yc = Math.cbrt(qs * qs / g); // debit satuan di ambang dan di peluncur (lembar 25: q = Q/B)
    let x0, x1, z0, z1; const pad = { l: 46, r: 14, t: 34, b: 28 }; x0 = G.beton ? -Math.max(14, 0.3 * G.xAk) : -Math.max(30, 0.14 * G.xAk), x1 = G.xAk + (G.beton ? Math.max(14, 0.3 * G.xAk) : Math.max(30, 0.12 * G.xAk)), z0 = G.beton ? -G.df - 2 : -G.Ds - 3, z1 = Math.max(h, G.hs) + Math.max(8, 0.2 * (G.hs + G.Ds));
    const sil = siluetDam(b, G); if (sil) { x0 = Math.min(x0, sil.xmin - 0.06 * (sil.xmax - sil.xmin)); x1 = Math.max(x1, sil.xmax + 0.04 * (sil.xmax - sil.xmin)); z1 = Math.max(z1, sil.zTop + Math.max(5, 0.16 * sil.zTop), h + Math.max(5, 0.16 * sil.zTop)); }
    const sx = (W - pad.l - pad.r) / (x1 - x0), sz = (H - pad.t - pad.b) / (z1 - z0); const X = (x) => pad.l + (x - x0) * sx, Z = (z) => H - pad.b - (z - z0) * sz;
    view = { x0, x1, z0, z1, W, H, pad, sx, sz, X, Z };
    const v = (x) => 0.9 * Math.sqrt(2 * g * Math.max(0.05, h - G.zf(x))); // kecepatan dari tinggi energi waduk, kehilangan 10 % (lembar 25 blok F)
    const qx = (x) => (x <= G.xt ? qs : x >= G.xm ? qc : qs + (qc - qs) * (x - G.xt) / Math.max(1e-6, G.xm - G.xt));
    let y1, v1; if (G.beton) { y1 = qc / Math.sqrt(2 * g * Math.max(0.05, h)); y1 = qc / Math.sqrt(2 * g * Math.max(0.05, h - y1)); v1 = qc / Math.max(1e-4, y1); } else { v1 = v(G.xToe); y1 = qc / v1; } // beton: rumus lembar 05 langkah 4 (energi dari lantai di dasar sungai, y1 dua iterasi); urugan: lembar 25 blok F
    const Fr1 = v1 / Math.sqrt(g * Math.max(1e-4, y1)), y2 = y1 / 2 * (Math.sqrt(1 + 8 * Fr1 * Fr1) - 1), Lj = Math.min(0.6 * G.Lk, Math.max(3, 6 * y2)); // panjang gulungan loncatan (skematis), sisa kolam setinggi kedalaman konjugasi
    const dT = Math.max(0, zt) + G.Ds, geserJ = alir && y2 > dT ? Math.min(0.8 * G.Lk, 1.5 * G.Lk * (y2 - dT) / Math.max(1e-6, y2)) : 0, xJ = G.xToe + geserJ; // kedalaman air hilir di atas lantai kolam (ambang akhir setinggi dasar sungai); bila kurang dari y2 loncatan terdorong ke hilir (letak skematis)
    const lr = Math.max(2, 4 * (h - G.za)); const mulus = (u) => 1 - (1 - u) * (1 - u);
    const zw = (x) => { // muka air
      if (!alir) { if (x < 0) return x < -La || h > G.zA ? h : -99; if (x >= (G.beton ? G.x0m : G.xToe - 2 * G.Ds) && x <= G.xAk) return Math.max(G.zf(x), x > G.xKo ? zt : 0); return x > G.xAk ? zt : -99; } // tanpa limpasan: genangan waduk, kolam olak penuh sampai ambang akhir, air hilir dari lubang
      if (x < 0) return x < -lr ? h : G.za + yc + (h - G.za - yc) * mulus(-x / lr);
      if (x < G.xToe) { const y = qx(x) / v(x), zj = G.zf(x) + Math.max(0.05, x < G.xt ? yc + (y - yc) * x / G.xt : y); return x > G.xt && zt > G.zf(x) ? Math.max(zj, zt) : zj; } // air hilir yang lebih tinggi menenggelamkan kaki pelimpah
      if (x < G.xKo) { const u = Math.min(1, Math.max(0, (x - xJ) / Lj)), zj = -G.Ds + y1 + (y2 - y1) * u * u * (3 - 2 * u); return Math.max(zj, zt); }
      const zk = Math.max(-G.Ds + y2, zt), u = Math.min(1, (x - G.xKo) / (G.xAk - G.xKo + 6)); return Math.max(G.zf(x) + 0.05, zk + (zt - zk) * u);
    };
    const La = sil && !G.beton ? Math.max(15, 3 * Math.max(1, h - G.zA)) : Infinity, mT = 1.5; // panjang saluran pengarah yang digambar, lereng tumpuan 1 : 1,5
    const isiPola = (k) => pola[k] || WARNA[k], zb = (x) => (x < -La ? Math.max(0, G.zA - (-La - x) / mT) : G.zf(x));
    let R = null; if (alir) { // gulungan (roller) loncatan hidrolik di kolam olak, skematis: permukaan berputar balik ke hulu, dasar ke hilir
      let xP = xJ; if (!geserJ) for (let k = 0; k <= 80; k++) { const x = G.xt + (G.xToe - G.xt) * k / 80; if (zt > G.zf(x) + qx(x) / v(x)) { xP = x; break; } } // loncatan tenggelam: mulai di titik pancaran masuk ke air hilir
      const xr1 = Math.min(G.xKo - 0.3, xP + Math.min(0.6 * G.Lk, Math.max(0.3 * G.Lk, 6 * y2))), cx = (xP + xr1) / 2, a = (xr1 - xP) / 2, zsR = zw(cx), dd = zsR - zb(cx);
      if (a * sx > 10 && dd * sz > 10) { const bz = Math.max(4 / sz, Math.min(0.32 * dd, 0.55 * a * sx / sz)); R = { xP, cx, a, bz, cz: Math.max(zb(cx) + bz + 0.05 * dd, zsR - bz - 0.06 * dd) }; }
    }
    const dalamR = (x, z) => R && ((x - R.cx) / R.a) ** 2 + ((z - R.cz) / R.bz) ** 2 < 1.1;
    const lukis = (X, Z, xa, xb, nn, sZ) => { // tanah, beton, mercu utama, air: dipakai gambar utama dan perbesaran mercu
      const xs = [...Array(nn + 1)].map((_, k) => xa + (xb - xa) * k / nn), Hb = Z(z0 - 50), tipis = 2.5 / sZ; // air di peluncur sangat tipis: tebal tampil paling sedikit 2,5 piksel
      const zwT = (x) => { const z = zw(x); return alir && x >= 0 && x < G.xToe && z > -90 ? Math.max(z, zb(x) + tipis) : z; };
      ctx.beginPath(); xs.forEach((x, k) => (k ? ctx.lineTo(X(x), Z(zb(x))) : ctx.moveTo(X(x), Z(zb(x))))); ctx.lineTo(X(xb), Hb); ctx.lineTo(X(xa), Hb); ctx.closePath(); ctx.fillStyle = isiPola('tanah'); ctx.fill();
      if (G.badan) { ctx.beginPath(); G.badan.forEach(([x, z], k) => (k ? ctx.lineTo(X(x), Z(z)) : ctx.moveTo(X(x), Z(z)))); ctx.closePath(); ctx.fillStyle = isiPola('beton'); ctx.fill(); ctx.strokeStyle = 'rgba(60,66,72,.55)'; ctx.lineWidth = 1; ctx.stroke(); } // tubuh beton bagian pelimpah sampai fondasi
      else { const tb = 1.2; ctx.beginPath(); xs.forEach((x, k) => (k ? ctx.lineTo(X(x), Z(zb(x))) : ctx.moveTo(X(x), Z(zb(x))))); for (let k = nn; k >= 0; k--) { const x = xs[k]; ctx.lineTo(X(x), Z(x >= -6 && x <= G.xAk + 2 ? Math.min(zb(x), x < 0 ? G.zA : x < G.xToe ? zb(x) : -G.Ds) - tb : zb(x))); } ctx.closePath(); ctx.fillStyle = isiPola('beton'); ctx.fill(); } // pelat beton 1,2 m (skematis)
      if (cel) { ctx.beginPath(); ctx.moveTo(X(0), Z(G.zA)); ctx.lineTo(X(0), Z(G.hs)); for (let k = 0; k <= 40; k++) { const x = G.xm * k / 40; ctx.lineTo(X(x), Z(G.hs - G.og(x))); } for (let k = 40; k >= 0; k--) { const x = G.xm * k / 40; ctx.lineTo(X(x), Z(zb(x))); } ctx.closePath(); ctx.fillStyle = 'rgba(154,161,168,0.6)'; ctx.fill(); ctx.strokeStyle = '#6d747b'; ctx.lineWidth = 1; ctx.setLineDash([4, 3]); ctx.stroke(); ctx.setLineDash([]); } // mercu utama di samping celah (di belakang bidang potong)
      if (isFinite(G.Hw) && G.Hw > 0) { ctx.beginPath(); for (let k = 0; k <= 60; k++) { const x = G.xt + (G.xAk - G.xt) * k / 60; const zz = Math.max(zb(x), -G.Ds) + G.Hw; k ? ctx.lineTo(X(x), Z(zz)) : ctx.moveTo(X(x), Z(zz)); } ctx.strokeStyle = '#6d747b'; ctx.lineWidth = 1.2; ctx.setLineDash([6, 4]); ctx.stroke(); ctx.setLineDash([]); }
      ctx.beginPath(); let ka = -1, ada0 = false; for (let k = 0; k <= nn; k++) { const zz = zwT(xs[k]); const ada = zz > zb(xs[k]) + 0.01; if (ada && ka < 0) { ka = k; ctx.moveTo(X(xs[k]), Z(zz)); } else if (ada) ctx.lineTo(X(xs[k]), Z(zz)); if ((!ada || k === nn) && ka >= 0) { const k2 = ada ? k : k - 1; for (let j = k2; j >= ka; j--) ctx.lineTo(X(xs[j]), Z(zb(xs[j]))); ctx.closePath(); ka = -1; ada0 = true; } }
      ctx.fillStyle = WARNA.air; if (ada0) { if (La < Infinity) ctx.globalAlpha = 0.8; ctx.fill(); ctx.globalAlpha = 1; } // urugan: timbunan di belakang air waduk tetap terlihat
      ctx.beginPath(); ka = -1; for (let k = 0; k <= nn; k++) { const zz = zwT(xs[k]); const ada = zz > zb(xs[k]) + 0.01; if (ada) { ka < 0 ? ctx.moveTo(X(xs[k]), Z(zz)) : ctx.lineTo(X(xs[k]), Z(zz)); ka = k; } else ka = -1; } ctx.strokeStyle = '#0b4f8a'; ctx.lineWidth = 1.6; ctx.stroke();
      // partikel: kecepatan = debit satuan / kedalaman
      if (alir) { const dm = 3 / Math.max(1e-6, X(1) - X(0)); ctx.strokeStyle = 'rgba(255,255,255,.95)'; ctx.lineCap = 'round'; // butir: garis pendek searah lintasan; tiap butir keenam berupa panah arah aliran
        for (const p of st.partBag) { if (p.x < xa || p.x > xb - dm) continue; const d = zwT(p.x) - zb(p.x); if (d <= 0) continue; const zz = zb(p.x) + p.o * d; if (dalamR(p.x, zz)) continue; // di dalam gulungan: diganti butir yang berputar
          const d2 = Math.max(0, zwT(p.x + dm) - zb(p.x + dm)), z2 = zb(p.x + dm) + p.o * d2, ang = Math.atan2(Z(z2) - Z(zz), X(p.x + dm) - X(p.x)), vv = Math.min(40, (p.x < 0 ? qs * 0.3 : qx(p.x)) / Math.max(0.05, zw(p.x) - zb(p.x)));
          ctx.globalAlpha = Math.max(0, Math.min(1, (p.x - x0) / (0.05 * (x1 - x0)), (x1 - p.x) / (0.05 * (x1 - x0))));
          if (p.k % 6 === 0) { ctx.lineWidth = 1.6; glif(X(p.x), Z(zz), ang, Math.max(6, Math.min(15, 5 + vv * 0.8))); }
          else { const Lg = Math.min(10, 2.5 + vv * 0.6); ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(X(p.x) - Math.cos(ang) * Lg, Z(zz) - Math.sin(ang) * Lg); ctx.lineTo(X(p.x), Z(zz)); ctx.stroke(); } }
        ctx.globalAlpha = 1; ctx.lineCap = 'butt'; }
    };
    st.partBag = st.partBag || []; { const kini = jamVis, dts = st.partT !== undefined && kini >= st.partT ? Math.min(0.4, (kini - st.partT) / 1000) : 0; st.partT = kini; const maju = dts * 2.5; // butir tetap mengalir saat banjir dijeda (seperti animasi bangunan lain)
      while (st.partBag.length < 180) st.partBag.push({ x: x0 + Math.random() * (x1 - x0), o: 0.08 + 0.84 * Math.random(), c: 0.75 + 0.5 * Math.random(), k: st.partBag.length });
      if (alir) for (const p of st.partBag) { const d = zw(p.x) - zb(p.x); if (!(d > 0.005)) { p.x = x0 + Math.random() * 0.08 * (x1 - x0); continue; } const q = p.x < 0 ? qs * 0.3 : p.x < G.xToe ? qx(p.x) : qc; p.x += Math.min(40, q / d) * maju * (p.c || 1) * 0.6; if (p.x > x1) { p.x = x0 + Math.random() * 0.05 * (x1 - x0); p.o = 0.08 + 0.84 * Math.random(); } } }
    if (sil) { // tubuh bendungan di belakang potongan pelimpah (satu animasi): abu muda, lalu tanah, beton dan air pelimpah digambar di depannya
      ctx.beginPath(); sil.poly.forEach(([x, z], k) => (k ? ctx.lineTo(X(x), Z(z)) : ctx.moveTo(X(x), Z(z)))); ctx.closePath(); ctx.fillStyle = G.beton ? 'rgba(128,136,146,0.42)' : 'rgba(160,140,110,0.42)'; ctx.fill();
      ctx.beginPath(); sil.atas.forEach(([x, z], k) => (k ? ctx.lineTo(X(x), Z(z)) : ctx.moveTo(X(x), Z(z)))); ctx.strokeStyle = 'rgba(55,62,70,.75)'; ctx.lineWidth = 1.3; ctx.stroke();
      if (h > sil.zTop + 0.005) { const tb = Math.max(0.15, Math.min(2.5, h - sil.zTop)); ctx.beginPath(); sil.atas.forEach(([x, z], k) => (k ? ctx.lineTo(X(x), Z(z + tb)) : ctx.moveTo(X(x), Z(z + tb)))); for (let k = sil.atas.length - 1; k >= 0; k--) ctx.lineTo(X(sil.atas[k][0]), Z(sil.atas[k][1])); ctx.closePath(); ctx.fillStyle = 'rgba(64,140,210,.75)'; ctx.fill(); } // air melimpas puncak tubuh
    }
    lukis(X, Z, x0, x1, 420, sz);
    if (R) { // gulungan loncatan berputar (jam tampilan ikut pilihan kecepatan) dan buih di permukaan loncatan
      const tR = jamVis / 1000, wR = 1.4 + Math.min(2, v1 / 8), pR = (th) => [X(R.cx + R.a * Math.cos(th)), Z(R.cz + R.bz * Math.sin(th))];
      ctx.save(); ctx.shadowColor = 'rgba(0,40,80,.5)'; ctx.shadowBlur = 3; ctx.setLineDash([5, 4]); ctx.strokeStyle = 'rgba(255,255,255,.7)'; ctx.lineWidth = 1.2; ctx.beginPath();
      for (let k = 0; k <= 48; k++) { const [a1, b1] = pR(2 * Math.PI * k / 48); k ? ctx.lineTo(a1, b1) : ctx.moveTo(a1, b1); } ctx.stroke(); ctx.setLineDash([]);
      for (let k = 0; k < 18; k++) { const th = tR * wR + 2 * Math.PI * k / 18; // permukaan bergerak ke hulu, dasar ke hilir
        if (k % 3 === 0) { const [a1, b1] = pR(th); ctx.strokeStyle = '#fff'; ctx.lineWidth = 1.8; glif(a1, b1, Math.atan2(-R.bz * Math.cos(th) * sz, -R.a * Math.sin(th) * sx), 9); }
        else for (let e = 0; e < 3; e++) { const [a1, b1] = pR(th - e * 0.07); ctx.fillStyle = 'rgba(255,255,255,' + (0.85 - 0.25 * e) + ')'; ctx.beginPath(); ctx.arc(a1, b1, 2.1 - 0.5 * e, 0, 7); ctx.fill(); } }
      ctx.shadowBlur = 0; const xa = R.xP - 0.15 * R.a, xb = R.cx + 0.9 * R.a; // buih: dari titik pancaran masuk sampai ujung gulungan, posisi tetap per butir (tidak berkedip)
      for (let k = 0; k < 26; k++) { const ph = jamVis / 900 + acakT(k, 7) * 6.28, fx = (acakT(k, 11) + jamVis / 7000 * (0.4 + 0.6 * acakT(k, 3))) % 1, x = xa + fx * (xb - xa), z = zw(x) - Math.min(0.6 * R.bz, 6 / sz) * (0.3 + 0.7 * acakT(k, 5)) * (0.5 + 0.5 * Math.sin(ph));
        ctx.fillStyle = 'rgba(255,255,255,' + ((0.35 + 0.5 * (0.5 + 0.5 * Math.sin(ph * 1.4 + k))) * Math.min(1, fx / 0.15, (1 - fx) / 0.15)).toFixed(3) + ')'; ctx.beginPath(); ctx.arc(X(x), Z(z), 1.4 + 3 * (0.5 + 0.5 * Math.sin(ph * 0.8 + 2 * k)), 0, 7); ctx.fill(); }
      ctx.restore();
    }
    const rectPb = () => { const iw = Math.min(400, (La < Infinity ? 0.4 : 0.5) * W), ih = Math.min(160, (La < Infinity ? 0.38 : 0.46) * H); return { iw, ih, ix: La < Infinity ? pad.l + 6 : W - pad.r - iw - 4, iy: La < Infinity ? H - pad.b - ih - 6 : pad.t + 2 }; };
    const perbesaran = () => { // perbesaran mercu (celah dan mercu utama) di pojok kanan atas: daerah ini hanya beberapa meter dibanding peluncur, digambar paling akhir
    const { iw, ih, ix, iy } = rectPb(); // satu animasi urugan: perbesaran di kiri bawah (dasar waduk), puncak timbunan tidak tertutup
    const ia = -Math.max(8, 2.2 * Math.max(0.5, h - G.zA)), ib = G.xm + Math.max(6, 0.6 * G.xm), izb = Math.min(G.zA, G.za) - 2.5, izt = Math.max(h, G.hs) + 1.8;
    const kolL = Math.min(178, 0.46 * iw), xKol = ix + iw - kolL; // kolom label di kanan kotak: label tidak menutupi gambar, garis penunjuk ke titiknya
    const isx = (iw - kolL - 44) / (ib - ia), isz = (ih - 30) / (izt - izb), IX = (x) => ix + 34 + (x - ia) * isx, IZ = (z) => iy + ih - 8 - (z - izb) * isz;
    ctx.save(); ctx.fillStyle = 'rgba(255,255,255,.95)'; ctx.strokeStyle = '#6a7580'; ctx.lineWidth = 1; ctx.fillRect(ix, iy, iw, ih); ctx.strokeRect(ix, iy, iw, ih);
    ctx.beginPath(); ctx.rect(ix + 1, iy + 1, iw - 2, ih - 2); ctx.clip(); { const lg = ctx.createLinearGradient(0, iy, 0, iy + ih); lg.addColorStop(0, '#dcecf9'); lg.addColorStop(1, '#f4f8fb'); ctx.fillStyle = lg; ctx.fillRect(ix, iy, iw, ih); }
    lukis(IX, IZ, ia, ib, 240, isz);
    ctx.fillStyle = '#4a5663'; ctx.font = '10px Segoe UI, Arial'; ctx.textAlign = 'right'; { const lk2 = niceStep((izt - izb) / 4); for (let z = Math.ceil(izb / lk2) * lk2; z <= izt; z += lk2) ctx.fillText(fmt(Math.abs(z) < 1e-9 ? 0 : z, lk2 < 1 ? 1 : 0), ix + 30, IZ(z) + 3); }
    const tI = (t, x, y, al, w) => { ctx.font = '600 11px Segoe UI, Arial'; ctx.textAlign = al || 'left'; { const tw = ctx.measureText(t).width, a0 = al === 'right' ? x - tw : al === 'center' ? x - tw / 2 : x; const geser = Math.min(0, ix + iw - 4 - (a0 + tw)) + Math.max(0, ix + 4 - Math.min(a0, ix + iw - 4 - tw)); x += geser; } /* label tetap di dalam kotak perbesaran */ ctx.lineWidth = 3; ctx.lineJoin = 'round'; ctx.strokeStyle = 'rgba(255,255,255,.92)'; ctx.strokeText(t, x, y); ctx.fillStyle = w || '#1d2733'; ctx.fillText(t, x, y); };
    ctx.fillStyle = 'rgba(255,255,255,.9)'; ctx.fillRect(xKol - 2, iy + 1, kolL + 1, ih - 2); ctx.strokeStyle = '#d3d9df'; ctx.beginPath(); ctx.moveTo(xKol - 2, iy + 20); ctx.lineTo(xKol - 2, iy + ih - 4); ctx.stroke();
    tI(T('perbesaran mercu pelimpah'), ix + 36, iy + 14, 'left', '#3d4650');
    const labP = []; // label di kolom kanan, diurutkan menurut tinggi titiknya, garis penunjuk ke titik di gambar
    if (h > izb) labP.push({ t: TF('muka waduk +{0} m', fmt(h, 2)), ax: IX(ia + 0.35 * (Math.min(0, ib) - ia)), ay: IZ(h), w: '#0b4f8a' });
    if (cel) { labP.push({ t: TF('mercu utama +{0} m', fmt(G.hs, 2)), ax: IX(G.xm * 0.35), ay: IZ(G.hs), w: '#6a1b9a' }); labP.push({ t: TF('ambang celah {0} m = MAN +{1} m', fmt(cel.bc, 1), fmt(G.za, 2)), ax: IX(ia + 0.6 * (Math.min(0, ib) - ia)), ay: IZ(G.za), w: '#6a1b9a' }); }
    else labP.push({ t: TF('mercu +{0} m', fmt(G.hs, 2)), ax: IX(G.xm * 0.35), ay: IZ(G.hs), w: '#6a1b9a' });
    ctx.font = '600 11px Segoe UI, Arial'; const baris = (t) => { if (ctx.measureText(t).width <= kolL - 8) return [t]; const k = t.lastIndexOf(' = ') > 0 ? t.lastIndexOf(' = ') : t.lastIndexOf(' ', Math.floor(t.length / 2)); return [t.slice(0, k), t.slice(k + 1)]; };
    labP.forEach((L) => { L.b = baris(L.t); L.hh = 13 * L.b.length; }); labP.sort((a2, b2) => a2.ay - b2.ay);
    let yS = iy + 26; labP.forEach((L) => { L.y = Math.max(yS, Math.min(L.ay - L.hh / 2 + 9, iy + ih - 4 - L.hh + 9)); yS = L.y + L.hh + 3; });
    for (let k = labP.length - 1; k >= 0; k--) { const L = labP[k], bawah = k < labP.length - 1 ? labP[k + 1].y - L.hh - 3 : iy + ih - 4 - L.hh + 9; if (L.y > bawah) L.y = bawah; } // tetap di dalam kotak
    for (const L of labP) { const yt = L.y - 4 + (L.hh - 13) / 2; ctx.strokeStyle = L.w; ctx.globalAlpha = 0.8; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(xKol + 2, yt); ctx.lineTo(xKol - 8, yt); ctx.lineTo(L.ax, L.ay); ctx.stroke(); ctx.globalAlpha = 1;
      ctx.fillStyle = L.w; ctx.beginPath(); ctx.arc(L.ax, L.ay, 2.4, 0, 7); ctx.fill(); L.b.forEach((t, i) => tI(t, xKol + 5, L.y + 13 * i, 'left', L.w)); }
    ctx.restore(); labelAdegan.push({ x: ix, y: iy, w: iw, h: ih });
    { ctx.save(); ctx.strokeStyle = '#6a7580'; ctx.lineWidth = 1; ctx.setLineDash([3, 3]); const rx = X(ia), ry = Z(izt), rw = X(ib) - X(ia), rh = Z(izb) - Z(izt); ctx.strokeRect(rx, ry, rw, rh); ctx.beginPath(); if (La < Infinity) { ctx.moveTo(rx, ry + rh); ctx.lineTo(ix + iw, iy); } else { ctx.moveTo(rx + rw, ry + rh / 2); ctx.lineTo(ix, iy + ih * 0.5); } ctx.stroke(); ctx.restore(); } // tanda daerah yang diperbesar
    };
    // sumbu dan label
    ctx.fillStyle = '#4a5663'; ctx.font = '11px Segoe UI, Arial'; ctx.textAlign = 'right'; const lk = niceStep((z1 - z0) / 5); for (let z = Math.ceil(z0 / lk) * lk; z <= z1; z += lk) ctx.fillText(fmt(Math.abs(z) < 1e-9 ? 0 : z, lk < 1 ? 1 : 0), pad.l - 6, Z(z) + 4);
    ctx.save(); ctx.translate(12, H / 2); ctx.rotate(-Math.PI / 2); ctx.textAlign = 'center'; ctx.fillText(T('tinggi dari dasar sungai di as (m)'), 0, 0); ctx.restore();
    ctx.textAlign = 'left'; ctx.fillText(T('← waduk'), pad.l + 4, H - 8); ctx.textAlign = 'right'; ctx.fillText(T('sungai hilir →'), W - pad.r - 4, H - 8);
    const tulis = (t, x, y, al, w, uk) => { ctx.font = '600 ' + (uk || 12) + 'px Segoe UI, Arial'; ctx.textAlign = al || 'left'; const lw = ctx.measureText(t).width; let xx = al === 'center' ? x - lw / 2 : al === 'right' ? x - lw : x; if (xx + lw > W - pad.r - 2) { x -= xx + lw - (W - pad.r - 2); xx = W - pad.r - 2 - lw; } if (xx < pad.l + 2) { x += pad.l + 2 - xx; xx = pad.l + 2; } /* label tidak terpotong tepi gambar */ labelAdegan.push({ x: xx - 2, y: y - 12, w: lw + 4, h: 15 }); ctx.lineWidth = 3; ctx.lineJoin = 'round'; ctx.strokeStyle = 'rgba(255,255,255,.92)'; ctx.strokeText(t, x, y); ctx.fillStyle = w || '#1d2733'; ctx.fillText(t, x, y); };
    if (h > G.zA) tulis(TF('muka waduk +{0} m', fmt(h, 2)), X(x0) + 6, Z(h) - 6, 'left', '#0b4f8a');
    tulis(cel ? TF('lebar mercu utama {0} m, celah {1} m', fmt(G.B, 0), fmt(cel.bc, 1)) : TF('mercu pelimpah +{0} m, lebar {1} m', fmt(G.hs, 2), fmt(G.B, 0)), X(G.xm + 6), Z(Math.max(h, G.hs)) - 8, 'left', '#6a1b9a', 11); // rincian elevasi ada di perbesaran
    { const xm = G.xm + 0.45 * (G.xToe - G.xm), zm = zb(xm); tulis(G.beton ? TF('muka hilir pelimpah 1 : {0}', fmt(G.md, 2)) : T('saluran peluncur 1 : 2'), X(xm) + 12, Z(zm) + 18, 'left', '#3d4650', 11);
      if (isFinite(G.Hw) && G.Hw > 0 && !$('cekUkuran').checked) { const xw = G.xm + 0.7 * (G.xToe - G.xm); tulis(TF('puncak dinding peluncur ({0} m di atas lantai)', fmt(G.Hw, 2)), X(xw) + 8, Z(zb(xw) + G.Hw) - 6, 'left', '#55606b', 11); } }
    const uk = $('cekUkuran').checked, ma = $('cekMukaAir').checked, koKecil = G.Lk * sx < 90; // kolam olak urugan hanya puluhan piksel: ukurannya cukup di label dan teks info
    tulis(uk && !koKecil ? TF('kolam olak {0}', G.tipeKo || '') : TF('kolam olak {0}, panjang {1} m', G.tipeKo || '', fmt(G.Lk, 0)), X((G.xToe + G.xKo) / 2), Z(-G.Ds) + 16, 'center', '#3d4650', 11);
    if (R && !uk) { ctx.font = '11px Segoe UI, Arial'; const tr = T('gulungan (roller) loncatan hidrolik, skematis'), wr = ctx.measureText(tr).width, yr = Z(R.cz - R.bz) + 13, xr = Math.max(pad.l + 2, Math.min(W - pad.r - wr - 2, X(R.cx) - wr / 2)); if (yr < Z(-G.Ds) - 4) { ctx.textAlign = 'left'; ctx.fillStyle = '#0b3d66'; ctx.fillText(tr, xr, yr); labelAdegan.push({ x: xr - 2, y: yr - 11, w: wr + 4, h: 14 }); } }
    if (!alir) tulis(T(cel ? 'Muka waduk di bawah ambang celah: belum ada air lewat pelimpah' : 'Muka waduk di bawah mercu: belum ada air lewat pelimpah'), X(x0) + 6, pad.t - 12, 'left', '#b3261e');
    if (sil) { tulis(TF('puncak bendungan +{0} m (tubuh di belakang pelimpah)', fmt(sil.zTop, 2)), X(sil.xc1) + 8, Z(sil.zTop) - 8, 'left', '#3d4650', 11); if (h > sil.zTop + 0.005) { ctx.fillStyle = 'rgba(198,40,40,.9)'; ctx.font = 'bold 15px Segoe UI, Arial'; ctx.textAlign = 'right'; ctx.fillText(T('MELUAP'), W - 16, 24); } }
    if (alir) panahDebit(x0 + (x1 - x0) * 0.015, Math.max(h, G.hs) + Math.max(3.2, 20 / sz), Os, T('debit pelimpah'));
    panahDebit(x1 - (x1 - x0) * 0.17, zt + 1.6, O, T('air keluar'));
    if (G.beton && !uk) tulis(TF('fondasi beton {0} m di bawah dasar sungai', fmt(G.df, 0)), X(G.xToe) + 8, Z(-G.df) - 6, 'left', '#3d4650', 11);
    if (uk || ma) { // ukuran gaya gambar kerja: merah = bangunan (lembar 05 / 25), biru = muka air saat ini; label menghindari label gambar dan kotak perbesaran
      const U = [], pxm = 1 / sx, pzm = 1 / sz, kk = /^Q\d+$/.test(S.kunci || '') ? ' ' + S.kunci : '';
      const dv = (lab, x, za, zb2, warna) => { if ([x, za, zb2].every(isFinite) && zb2 - za > 0.05) U.push({ lab, x1: x, z1: za, x2: x, z2: zb2, n: zb2 - za, sat: 'm', arah: 'v', warna }); };
      const dh = (lab, xa, xb, z, warna) => { if ([xa, xb, z].every(isFinite) && xb - xa > 0.05) U.push({ lab, x1: xa, z1: z, x2: xb, z2: z, n: xb - xa, sat: 'm', arah: 'h', warna }); };
      if (uk) {
        if (G.beton) { const xk = G.xuF - 16 * pxm; dv('kedalaman fondasi', xk, -G.df, 0); dv('tinggi mercu pelimpah', xk, 0, G.hs); dv('H_d tinggi tekan rencana', xk, G.hs, G.hs + G.Hd); dh('panjang dasar bangunan', G.xuF, G.xAk, -G.df - 14 * pzm, '#55606b'); }
        else { U.push({ lab: cel ? 'ambang celah +' : 'mercu pelimpah +', x1: 0, z1: G.za, x2: 0, z2: G.za, n: G.za, sat: 'm', arah: 't' }); dv('tinggi ambang dari lantai pengarah', -14 * pxm, G.zA, G.za); if (cel) dv('mercu utama di atas ambang celah', G.xm + 12 * pxm, G.za, G.hs);
          dh('panjang saluran peluncur', G.xt, G.xToe, -G.Ds - 1.2 - 16 * pzm); if (isFinite(G.Hw) && G.Hw > 0) dv('tinggi dinding peluncur', G.xToe + 10 * pxm, -G.Ds, -G.Ds + G.Hw); }
        if (!koKecil) { dh('panjang kolam olak', G.xToe, G.xKo, -G.Ds - (G.beton ? G.ts : 1.2) - 16 * pzm); dv('penurunan lantai kolam olak', G.xKo - 10 * pxm, -G.Ds, 0); }
        if (sil) dv('tinggi bendungan', sil.xc1 + 12 * pxm, 0, sil.zTop);
      }
      if (ma && alir) {
        if (cel) { dv(T('tinggi air di atas ambang celah') + kk, -8 * pxm, G.za, h, BIRU_UKUR); if (h > G.hs + 0.05) dv(T('tinggi air di atas mercu utama pelimpah') + kk, G.xm * 0.55, G.hs, h, BIRU_UKUR); }
        else dv(T('tinggi air di atas mercu pelimpah') + kk, -8 * pxm, G.hs, h, BIRU_UKUR);
        if (!koKecil) { if (!(zt > -G.Ds + y1 + 0.02) || geserJ) dv(T('y₁ kedalaman masuk kolam olak') + kk, G.xToe + 8 * pxm, -G.Ds, -G.Ds + y1, BIRU_UKUR);
        const xy2 = Math.min(G.xKo - 26 * pxm, xJ + Lj + 8 * pxm); dv(T('y₂ kedalaman konjugasi') + kk, xy2, -G.Ds, -G.Ds + y2, BIRU_UKUR);
        const xk2 = G.xKo - 34 * pxm, dk = zw(xk2) + G.Ds; if (Math.abs(dk - y2) > 0.1 && xk2 - xy2 > 20 * pxm) dv(T('kedalaman air di kolam olak') + kk, xk2, -G.Ds, -G.Ds + dk, BIRU_UKUR);
        dv(T('kedalaman air hilir') + kk, G.xAk + 0.3 * (x1 - G.xAk), 0, zt, BIRU_UKUR); }
      }
      if (!G.beton) { const r = rectPb(); labelAdegan.push({ x: r.ix, y: r.iy, w: r.iw, h: r.ih }); }
      gambarUkuranExcel(U, null);
    }
    if (!G.beton) perbesaran();
    const tepiZ = st.tepiDesain !== null ? st.tepiDesain + (st.tepi[b.id] || 0) : null, meluap = tepiZ !== null && air.tingkat > tepiZ + 1e-6;
    $('kInfo').textContent = (alir ? (cel && Om > 0.05 ? TF('Pelimpah mengalirkan {0} m³/s: lewat celah {1} m³/s dan di atas mercu utama {2} m³/s', fmt(Os, 1), fmt(Oc, 1), fmt(Om, 1)) : TF('Pelimpah mengalirkan {0} m³/s', fmt(Os, 1))) + '. ' + TF(G.beton ? 'Kecepatan di kaki pelimpah {0} m/s, kedalaman masuk kolam olak {1} m, kedalaman konjugasi {2} m, air hilir {3} m' : 'Kecepatan di kaki peluncur {0} m/s, kedalaman masuk kolam olak {1} m, kedalaman konjugasi {2} m, air hilir {3} m', fmt(v1, 1), fmt(y1, y1 < 0.1 ? 3 : 2), fmt(y2, 2), fmt(zt, 2))
      : T(cel ? 'Muka waduk di bawah ambang celah: belum ada air lewat pelimpah' : 'Muka waduk di bawah mercu: belum ada air lewat pelimpah')) + '. ' + TF('Muka waduk {0} m di atas dasar sungai', fmt(h, 2))
      + (alir ? '. ' + (geserJ ? TF('Air hilir di atas lantai kolam {0} m lebih dangkal dari kedalaman konjugasi {1} m: loncatan terdorong ke hilir (letak skematis)', fmt(dT, 2), fmt(y2, 2)) : TF('Loncatan air terjadi di kolam olak: air di atas lantai kolam {0} m tidak kurang dari kedalaman konjugasi {1} m', fmt(dT, 2), fmt(y2, 2))) : '');
    if (G.beton) $('pGambar').textContent = T('Potongan pelimpah di tubuh bendungan beton: mercu WES, muka hilir, kolam olak dan fondasi.') + ' ' + T(b.seriR ? 'Bentuk dari lembar 05 langkah 4 dan 5, lebar pelimpah dan debit pelimpah dari Excel desain akhir lembar 03 langkah 3D.' : 'Bentuk dari lembar 05 langkah 4 dan 5, debit pelimpah dihitung dari muka waduk dengan rumus lembar 05 (C·B·h^1,5).'); else
    $('pGambar').textContent = T(cel ? 'Potongan memanjang pelimpah di tumpuan, lewat celah: ambang celah setinggi MAN, mercu utama di samping celah (abu muda), saluran peluncur 1 : 2 dan kolam olak.' : 'Potongan memanjang pelimpah di tumpuan: mercu ogee, saluran peluncur 1 : 2 dan kolam olak.') + ' ' + T('Bentuk dari lembar 25 blok F, debit pelimpah dari Excel desain akhir lembar 03 langkah 3D. Skala tegak dibesarkan.');
    if (sil) $('pGambar').textContent = T(G.beton ? 'Satu animasi: potongan lewat mercu pelimpah di depan, bagian tubuh bendungan yang bukan pelimpah (abu muda, panel gambar Excel) di belakangnya. Saat muka waduk naik di atas mercu, banjir mengalir lewat pelimpah ke kolam olak.' : 'Satu animasi: potongan memanjang pelimpah di tumpuan (depan) dan timbunan bendungan di belakangnya (coklat muda, panel gambar Excel, as bendungan segaris ambang pelimpah). Saat muka waduk naik di atas ambang, banjir mengalir lewat pelimpah, bukan lewat tubuh bendungan.') + ' ' + $('pGambar').textContent;
    $('legenda').innerHTML = ['air', 'beton', 'tanah'].map((k) => '<span><i style="background:' + WARNA[k] + '"></i>' + T(NAMA_LAPIS[k]) + '</span>').join('') + (cel ? '<span><i style="background:rgba(154,161,168,0.55);border:1px dashed #6d747b"></i>' + T('mercu utama (di samping celah)') + '</span>' : '') + '<span><i style="background:#fff;border:1px solid #9aa1a8"></i>' + T('arah aliran') + '</span>';
    statusLuap(air, tepiZ, meluap); gambarGrafik(); return true;
  }
  function panahDebit(x, z, Q, label, kiriKeKanan) {
    const X = view.X(x), Z = view.Z(z), L = 46, t = 7;
    ctx.save(); ctx.fillStyle = 'rgba(1,56,128,0.92)'; ctx.beginPath(); ctx.moveTo(X, Z - t / 2); ctx.lineTo(X + L - 12, Z - t / 2); ctx.lineTo(X + L - 12, Z - t * 1.4); ctx.lineTo(X + L, Z); ctx.lineTo(X + L - 12, Z + t * 1.4); ctx.lineTo(X + L - 12, Z + t / 2); ctx.lineTo(X, Z + t / 2); ctx.closePath(); ctx.fill();
    ctx.font = '600 12px Segoe UI, Arial'; ctx.textAlign = 'left'; const tt = label + ' ' + fmt(Q, 1) + ' m³/s'; const w = ctx.measureText(tt).width;
    ctx.fillStyle = 'rgba(255,255,255,.92)'; ctx.fillRect(X - 2, Z - 26, w + 8, 17); ctx.fillStyle = '#013880'; ctx.fillText(tt, X + 2, Z - 13); ctx.restore();
    labelAdegan.push({ x: X - 3, y: Z - 27, w: Math.max(w + 10, L + 2), h: 19 + t * 1.4 }); // label dan panah: label ukuran menghindarinya
  }
  function gambarPartikel(air, dt) {
    const j = st.b.jenis;
    if (j === 'bendungan' && st.lubang) return; // digambar setelah lubang
    const silang = j === 'kolam' || j === 'tanggul';
    const W = air.W; const xs0 = view.x0, xs1 = view.x1;
    const Qrel = air.Q !== undefined && st.ser.Qd ? Math.max(0.05, air.Q / st.ser.Qd) : 0.6;
    ctx.fillStyle = 'rgba(255,255,255,0.85)'; ctx.strokeStyle = 'rgba(255,255,255,0.8)'; ctx.lineWidth = 1.6;
    for (const p of partikel) {
      const x = xs0 + p.x * (xs1 - xs0);
      const top = zAt(W, x, 'r'); const bot = bawahAir(x);
      const dalam = top - bot;
      if (top === null || top <= -90 || dalam < 0.05) { p.x = Math.random() * 0.3; continue; }
      const z = bot + p.f * dalam;
      if (silang) {
        const r = 1.5 + 1.2 * Math.sin(perf / 300 + p.u * 10);
        ctx.beginPath(); ctx.arc(view.X(x), view.Z(z), Math.max(0.5, r), 0, 7); ctx.fill();
        continue;
      }
      if (j === 'floodway' && !air.alir) { p.x = Math.random(); continue; }
      let v = Qrel * 2.2 / Math.max(dalam, 0.25) * p.u; v = Math.min(v, 9);
      if (j === 'bendungan' && x < 30) v *= 0.15;
      const dx = v * dt * 0.06 * (j === 'floodway' ? (xs1 - xs0) / 60 : 1); // floodway: profil 4,9 km, panah dipercepat sebanding panjang gambar
      const X = view.X(x), Z = view.Z(z);
      const x2 = x + 0.4, t2 = zAt(W, x2, 'r'), b2 = bawahAir(x2); const z2 = t2 !== null && t2 > -90 ? b2 + p.f * (t2 - b2) : z;
      const ang0 = Math.atan2(view.Z(z2) - Z, view.X(x2) - X); const ang = (st.arah || 1) < 0 ? ang0 + Math.PI : ang0;
      const kh = Math.min(1, dt / 160); p.vs = p.vs === undefined ? v : p.vs + (v - p.vs) * kh; // kecepatan dan arah dihaluskan: tidak melompat di perubahan kedalaman
      if (p.ang === undefined) p.ang = ang; else { let da = ang - p.ang; da = Math.atan2(Math.sin(da), Math.cos(da)); p.ang += da * Math.min(1, dt / 110); }
      if (p.u > 0.95) { ctx.globalAlpha = Math.max(0, Math.min(1, p.x / 0.05, (1 - p.x) / 0.05)); glif(X, Z, p.ang, Math.max(5, Math.min(14, 4 + p.vs * 1.6))); ctx.globalAlpha = 1; }
      p.x += (st.arah || 1) * (dx * (p.vs / Math.max(1e-6, v))) / (xs1 - xs0);
      if (p.x > 1) { p.x = Math.random() * 0.15; p.f = 0.1 + 0.8 * Math.random(); p.vs = undefined; p.ang = undefined; }
      if (p.x < 0) { p.x = 0.85 + Math.random() * 0.15; p.f = 0.1 + 0.8 * Math.random(); p.vs = undefined; p.ang = undefined; }
    }
  }
  function gambarBuih(W) {
    // buih di loncatan air: muka air naik tajam ke arah hilir
    for (let i = 1; i < W.length; i++) {
      const [x0, z0] = W[i - 1], [x1, z1] = W[i];
      if (z0 <= -90 || z1 <= -90) continue;
      if (z1 - z0 > 0.25 && x1 - x0 < 15 && x1 > x0) {
        for (let k = 0; k < 14; k++) {
          const ph = perf / 900 + acakT(k, i) * 6.28, fx = (acakT(k, i + 0.5) + perf / 6000 * (0.5 + acakT(k, 3))) % 1; const x = x0 + fx * (x1 - x0); const z = zAt(W, x) - 0.4 * (0.5 + 0.5 * Math.sin(ph));
          ctx.fillStyle = 'rgba(255,255,255,' + (0.35 + 0.5 * (0.5 + 0.5 * Math.sin(ph * 1.4 + k))) * Math.min(1, fx / 0.15, (1 - fx) / 0.15) + ')';
          ctx.beginPath(); ctx.arc(view.X(x), view.Z(z), 1.5 + 3.5 * (0.5 + 0.5 * Math.sin(ph * 0.8 + 2 * k)), 0, 7); ctx.fill();
        }
      }
    }
  }
  // gulungan (roller) loncatan hidrolik, skematis: permukaan berputar balik ke hulu di kolam olak
  function gambarRoller(zm) {
    const L = st.geo.L, sl = L.s; if (!sl || sl.length < 3) return;
    const zc = Math.max(...sl.map((p) => p[1])); let ic = -1; sl.forEach((p, i) => { if (Math.abs(p[1] - zc) < 1e-9) ic = i; });
    if (ic < 0 || ic >= sl.length - 1) return;
    const hilir = sl.slice(ic + 1); const zf = Math.min(...hilir.map((p) => p[1]));
    const i0 = hilir.findIndex((p) => Math.abs(p[1] - zf) < 1e-6); const lantai = []; for (let i = i0; i < hilir.length && Math.abs(hilir[i][1] - zf) < 1e-6; i++) lantai.push(hilir[i]); if (lantai.length < 2) return;
    const xb0 = lantai[0][0], xb1 = lantai[lantai.length - 1][0]; if (xb1 - xb0 < 2) return;
    const xa = xb0 + 0.15 * (xb1 - xb0), xe = xb0 + 0.7 * (xb1 - xb0), cx = (xa + xe) / 2;
    // tinggi roller mengikuti muka air hilir (bukan pancaran jatuh): ambil muka terendah dari tengah sampai ujung lantai
    let zs = null; for (let k = 0; k <= 12; k++) { const z = zm(cx + (xb1 - cx) * k / 12); if (z !== null && (zs === null || z < zs)) zs = z; }
    if (zs === null || zs <= zf + 0.8) return;
    const d = zs - zf, a = (xe - xa) / 2, bz = Math.min(0.3 * d, 0.6 * a), cz = zs - bz - 0.05 * d;
    const t = jamVis / 1000, w = 1.6; // jam tampilan ikut pilihan kecepatan
    ctx.save(); ctx.shadowColor = 'rgba(0,40,80,.55)'; ctx.shadowBlur = 3;
    ctx.setLineDash([5, 4]); ctx.strokeStyle = 'rgba(255,255,255,.75)'; ctx.lineWidth = 1.3; ctx.beginPath();
    for (let k = 0; k <= 48; k++) { const th = 2 * Math.PI * k / 48; const X = view.X(cx + a * Math.cos(th)), Z = view.Z(cz + bz * Math.sin(th)); k ? ctx.lineTo(X, Z) : ctx.moveTo(X, Z); }
    ctx.stroke(); ctx.setLineDash([]);
    for (let k = 0; k < 18; k++) {
      const th = t * w + 2 * Math.PI * k / 18;
      if (k % 3 === 0) { const ang = Math.atan2(-bz * Math.cos(th) * view.sz, -a * Math.sin(th) * view.sx); ctx.strokeStyle = '#ffffff'; ctx.lineWidth = 2; glif(view.X(cx + a * Math.cos(th)), view.Z(cz + bz * Math.sin(th)), ang, 10); }
      else for (let e = 0; e < 3; e++) { const tt = th - e * 0.07; ctx.fillStyle = 'rgba(255,255,255,' + (0.85 - 0.25 * e) + ')';
        ctx.beginPath(); ctx.arc(view.X(cx + a * Math.cos(tt)), view.Z(cz + bz * Math.sin(tt)), 2.2 - 0.5 * e, 0, 7); ctx.fill(); }
    }
    // panah di puncak: permukaan bergerak ke hulu
    const X0 = view.X(cx + 0.25 * a), X1 = view.X(cx - 0.25 * a), Zt = view.Z(cz + bz);
    ctx.strokeStyle = '#ffffff'; ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(X0, Zt); ctx.lineTo(X1, Zt); ctx.lineTo(X1 + 6, Zt - 4); ctx.moveTo(X1, Zt); ctx.lineTo(X1 + 6, Zt + 4); ctx.stroke();
    ctx.font = '11px Segoe UI, Arial'; ctx.textAlign = 'center'; ctx.fillStyle = '#0b3d66';
    ctx.shadowBlur = 0; if (!($('cekUkuran') && $('cekUkuran').checked && st.geo.ukr && st.geo.ukr.length)) { const tr = T('gulungan (roller) loncatan hidrolik, skematis'), wr = ctx.measureText(tr).width, al = ctx.textAlign, X0 = al === 'center' ? view.X(cx) - wr / 2 : al === 'right' ? view.X(cx) - wr : view.X(cx); ctx.lineJoin = 'round'; ctx.lineWidth = 3; ctx.strokeStyle = 'rgba(255,255,255,.9)'; ctx.strokeText(tr, view.X(cx), view.Z(cz - bz) + 14); ctx.fillText(tr, view.X(cx), view.Z(cz - bz) + 14); labelAdegan.push({ x: X0 - 2, y: view.Z(cz - bz) + 2, w: wr + 4, h: 15 }); } // kotaknya dicatat agar label ukuran tidak menimpa
    ctx.restore();
  }
  let perf = 0, jamVis = 0; // jamVis: jam tampilan partikel dan pusaran (ms), dikali pilihan kecepatan
  function gambar(dt) {
    const b = st.b; if (!b) return; if (b.jenis === 'mangrove') return gambarMg(dt);
    const air = hitungAir(b, st.t);
    if (b.jenis === 'kolam' && bagKolam(b) !== 'ko' && gambarBagianKolam(dt, air)) return; // inlet / outlet kolam
    if (b.jenis === 'bendungan' && bagDam(b) === 'pl' && gambarPelimpahUrugan(dt, air)) return; // pelimpah bendungan (urugan di tumpuan, beton di tubuh)
    const Wasli = air.W; air.W = rapat(air, dt); air.Wasli = Wasli;
    const J = JENIS[tipe(b)]; const L = st.geo.L;
    const W = kan.clientWidth, H = kan.clientHeight;
    ctx.clearRect(0, 0, W, H);
    labelAdegan = [];
    const lang = ctx.createLinearGradient(0, 0, 0, H); lang.addColorStop(0, '#dcecf9'); lang.addColorStop(1, '#f4f8fb'); ctx.fillStyle = lang; ctx.fillRect(0, 0, W, H);
    const tepiZ = st.tepiDesain !== null ? st.tepiDesain + (st.tepi[b.id] || 0) : null;
    const zUtama = tepiZ !== null && st.tgUtama ? tepiZ + st.tgUtama : null; // kolam: puncak tanggul utama
    const meluap = tepiZ !== null && air.tingkat > (zUtama !== null ? zUtama : tepiZ) + 1e-6, darurat = zUtama !== null && !meluap && air.tingkat > tepiZ + 1e-6;

    // lapisan
    for (const [gaya, a, bw] of J.lapisan) {
      let atas, bawah;
      if (a === 'w') atas = air.W; else atas = L[a];
      if (!atas) continue;
      if (bw === 'base') bawah = L.e ? gabungMaks(L.s, L.e) : L.s;
      else bawah = bw ? L[bw] : null;
      if (gaya === 'air' && b.jenis === 'floodway' && (!air.alir || air.penuh === false)) { pita(L.w, L.s, 'udara'); } // pipa kosong: rongga di dalam pipa
      if (gaya === 'air' && meluap) { ctx.save(); pita(atas, bawah, 'air'); ctx.restore(); }
      else pita(atas, bawah, gaya);
    }
    // timbunan tanggul juga di atas air (air tidak menembus tanggul)
    if (b.jenis === 'tanggul') pita(L.t, L.g, 'urug');
    if (b.jenis === 'kolam' && meluap) { /* air menutup seluruh lebar */ }
    st.lind = b.seriKol ? null : gambarLindungan(b); gambarDrain();
    if (b.tipe === 'bendungGerak' && st.bukaPintu) {
      const P = st.bukaPintu, z1 = Math.min(P.buka, air.tingkat);
      ctx.fillStyle = 'rgba(64,140,210,0.9)'; ctx.fillRect(view.X(P.x0), view.Z(z1), (P.x1 - P.x0) * view.sx, view.Z(0) - view.Z(z1));
      ctx.fillStyle = '#5b6b7a'; ctx.fillRect(view.X(P.x0) + 2, view.Z(P.buka + P.hg), (P.x1 - P.x0) * view.sx - 4, view.Z(P.buka) - view.Z(P.buka + P.hg));
      teks(T('daun pintu'), P.x1 + 0.4, P.buka + 0.6, '#38424c');
    }

    // garis muka air dan buih
    garis(air.W, meluap ? '#c62828' : '#0b4f8a', meluap ? 2.4 : 1.6);
    if (b.jenis === 'bendung' || b.jenis === 'sabo' || b.jenis === 'checkdam') gambarBuih(air.W);
    gambarPartikel(air, dt);
    if ((b.jenis === 'bendung' && !(b.tipe === 'bendungGerak' && st.bukaPintu && st.bukaPintu.Q >= st.bukaPintu.Qa)) || b.jenis === 'sabo' || b.jenis === 'checkdam' || (b.jenis === 'bendungan' && !b.seriKol && !(b.seriR && st.ser.Ol))) gambarRoller((x) => { const z = zAt(air.W, x); return z === null || z <= -90 ? null : z; });
    // dinding tepi di belakang (bendung, sabo, checkdam)
    if (tepiZ !== null && (b.jenis === 'bendung' || b.jenis === 'sabo' || b.jenis === 'checkdam')) {
      const s = L.s; const zc = Math.max(...s.map((p) => p[1]));
      const xa = s.find((p) => p[1] > 0.05)[0] - 2; const xb = [...s].reverse().find((p) => Math.abs(p[1] - zc) < 1e-9)[0] + 1.5;
      garis([[view.x0, tepiZ], [view.x1, tepiZ]], meluap ? '#c62828' : '#55606b', 1.2, [6, 5]);
      teks(T(J.pendek) + ' ' + T('(di kiri dan kanan alur)'), view.x0 + 0.5, tepiZ + 0.25, meluap ? '#c62828' : '#38424c');
    }
    if (zUtama !== null) { // kolam: tanggul utama 0,5 m di atas mercu ruas pelimpah darurat (Excel 08 Tabel K2)
      garis([[view.x0, zUtama], [view.x1, zUtama]], meluap ? '#c62828' : '#55606b', 1.2, [6, 5]);
      teks(TF('puncak tanggul utama ({0} m di atas mercu ruas pelimpah darurat)', fmt(st.tgUtama, 2)), view.x0 + 0.5, zUtama + 0.25, meluap ? '#c62828' : '#38424c', 'left', 11);
    }
    if (tepiZ !== null && b.jenis === 'bendungan') {
      garis([[view.x0, tepiZ], [view.x1, tepiZ]], meluap ? '#c62828' : '#55606b', 1.2, [6, 5]);
      teks(T('puncak bendungan'), view.x0 + 0.5, tepiZ + 0.25, meluap ? '#c62828' : '#38424c');
    }


    // tanah eksisting (median DEM) dari Excel 90, garis putus coklat
    const labelTebing = []; // label garis tebing/tanggul ditulis setelah semua garis, supaya tidak tertimpa garis lain
    for (const nm in st.geo.putus || {}) { const P0 = st.geo.putus[nm], beton = /^batas lapis beton/.test(nm); const ruas = [[]]; for (const q of P0) { if (q) ruas[ruas.length - 1].push(q); else ruas.push([]); }
      // puncak tebing eksisting kiri (putus coklat tua), kanan (titik kuning tua), puncak tanggul ruas (hijau tua) dari Excel 90 lembar 02/03/04
      const GAYA_TEBING = [[/^puncak tebing kiri/, '#7f6000', 1.6, [7, 4], 'kiri'], [/^puncak tebing kanan/, '#bf9000', 2, [2, 3], 'kanan'], [/^puncak tanggul \(/, '#006400', 2, [], 'tengah']];
      const gt = GAYA_TEBING.find((g2) => g2[0].test(nm));
      if (gt) { const zTop = view.z1 - 0.35; let zMaks = -Infinity; const RR = ruas.filter((q) => q.length > 1).map((R) => R.map((q) => { zMaks = Math.max(zMaks, q[1]); return [q[0], Math.min(q[1], zTop)]; })); // di atas batas gambar: digambar di tepi atas, nilainya di label
        for (const R of RR) { garis(R, 'rgba(255,255,255,.75)', gt[2] + 2.2); garis(R, gt[1], gt[2], gt[3]); } if (!RR.length) continue; // alas putih agar terbaca di atas air atau endapan
        let lab = T(nm.replace(/\s*\((DEM, median|hulu, lihat ruas)\)\s*$/, '')); if (zMaks > zTop + 1e-6) lab += ' ' + TF('(sampai {0} m, di atas batas gambar)', fmt(zMaks, 2));
        const ma = air && isFinite(air.tingkat) ? air.tingkat : -1e9;
        const dz = 15 / view.sz, naik = (z) => z + 0.25 * dz + 4 / view.sz, turun = (z) => z - dz; // satu baris teks di atas atau di bawah garis
        labelTebing.push(() => {
        if (gt[4] === 'kiri') { const R = RR[0], x0 = R[0][0], x1 = R[R.length - 1][0], c = []; for (const f of [0.27, 0.5, 0.15, 0.7]) { const xq = x0 + (x1 - x0) * f, zq = zAt(R, xq); c.push([xq, naik(zq), 'center'], [xq, turun(zq), 'center']); } teksBebas(lab, c, gt[1], 11); }
        else if (gt[4] === 'kanan') { const R = RR[RR.length - 1], p = R[R.length - 1], xp = Math.min(p[0], view.x1) - 0.3, c = []; for (const dx of [0, 0.25, 0.5]) { const xq = xp - (xp - R[0][0]) * dx, zq = zAt(R, xq); c.push([xq, turun(zq), 'right'], [xq, naik(zq), 'right']); } teksBebas(lab, c, gt[1], 11); }
        else { const R = RR.sort((a2, b2) => b2.length - a2.length)[0], x0 = R[0][0], x1 = R[R.length - 1][0], c = []; for (const f of [0.5, 0.75, 0.25]) { const xq = x0 + (x1 - x0) * f, zq = zAt(R, xq); c.push([xq, naik(zq), 'center'], [xq, turun(zq), 'center']); } teksBebas(lab, c, gt[1], 11); }
        });
        continue; }
      for (const R of ruas) if (R.length > 1) garis(R, beton ? '#8b0000' : '#8d6e63', beton ? 1.5 : 1.3, [5, 4]);
      if (beton) { const R = ruas.filter((q) => q.length > 1).sort((a2, b2) => b2.length - a2.length)[0]; if (R) { const m = R[Math.floor(R.length / 2)]; teks(T(nm), m[0] + 0.3, m[1] - 0.25, '#8b0000', 'left', 11); } continue; }
      const P = P0; const e = P[P.length - 1]; const ma = air && isFinite(air.tingkat) ? air.tingkat : -1e9; // label tidak boleh tertimpa garis muka air
      teks(T(nm), Math.min(e[0], view.x1) - 0.3, Math.abs(ma - e[1]) < 0.7 ? Math.max(e[1], ma) + 0.45 : e[1] + 0.3, '#6d4c41', 'right', 11); }
    for (const f of labelTebing) f();

    // garis bantu
    if (b.kolamBd && st.geo.kolamBd) { const kb = st.geo.kolamBd, x0 = kb.xd - kb.m * 0.35, x1 = kb.xe + kb.m * 0.35;
      garis([[kb.xd - 0.2, kb.hk], [kb.xe + 0.2, kb.hk]], '#6a1b9a', 1.3, [5, 4]);
      teks(TF('mercu bendung Bd +{0} m (di hilir kolam)', fmt(kb.zl + kb.hk, 2)), kb.xe - 1.5, kb.hk - 15 / view.sz, '#6a1b9a', 'right'); void x0; void x1; }
    if (b.jenis === 'bendungan') {
      const e = st.geo.ekstra; const ms = num(e['mercu pelimpah']); const qc = num(e['MA banjir cek Q1000']);
      const cel = celahRevisi(b), xKanan = (z) => (b.seriKol ? potongLereng(st.geo.L.r, z, false) : 30);
      if (isFinite(ms)) { garis([[view.x0, ms], [xKanan(ms), ms]], '#6a1b9a', 1.2, [4, 4]); teks(T(cel ? 'mercu utama pelimpah (bagian lain dari as)' : 'mercu pelimpah (bagian lain dari as)'), view.x0 + 0.5, ms + 5 / view.sz, '#6a1b9a'); }
      if (isFinite(ms) && cel) { const zc = ms - cel.dz; garis([[view.x0, zc], [xKanan(zc), zc]], '#6a1b9a', 1.2, [1.5, 3]); teks(TF('ambang celah pelimpah {0} m setinggi MAN', fmt(cel.bc, 1)), view.x0 + 0.5, zc - 14 / view.sz, '#6a1b9a'); } // label di bawah garis agar tidak bertumpuk dengan label mercu utama
      const lub = st.lubang; if (lub) {
        const terisi = air.tingkat > lub.z0 + 0.05;
        const S0 = st.geo.L.s; const poli = [];
        for (let k = 0; k <= 60; k++) { const x = lub.x0 + (lub.x1 - lub.x0) * k / 60; poli.push([x, Math.max(lub.z0, Math.min(lub.z1, zAt(S0, x)))]); }
        poli.push([lub.x1, lub.z0], [lub.x0, lub.z0]);
        ctx.beginPath(); poli.forEach(([x, z], i) => (i ? ctx.lineTo(view.X(x), view.Z(z)) : ctx.moveTo(view.X(x), view.Z(z)))); ctx.closePath();
        ctx.fillStyle = terisi ? 'rgba(20,90,160,0.92)' : '#2b333b'; ctx.fill(); ctx.strokeStyle = '#1d2733'; ctx.lineWidth = 1; ctx.stroke();
        if (terisi && Oj(air) > 0.01) semburan(air, lub);
        if (terisi && Oj(air) > 0.01) { // panah bergerak di dalam lubang
          ctx.save(); ctx.beginPath(); poli.forEach(([x, z], i) => (i ? ctx.lineTo(view.X(x), view.Z(z)) : ctx.moveTo(view.X(x), view.Z(z)))); ctx.closePath(); ctx.clip(); ctx.strokeStyle = 'rgba(255,255,255,.9)'; ctx.lineWidth = 1.8;
          const kuat = Math.min(1, kuatLubang(Oj(air))); const jarak = 2.2, geser = ((perf / 1000) * (1.5 + 4 * kuat) * (st.main ? 1 : 0.35) * (st.arah || 1)) % jarak;
          for (const o of [0.3, 0.7]) { const z = lub.z0 + (lub.z1 - lub.z0) * o; for (let xx = lub.x0 - jarak + ((geser + jarak) % jarak); xx < lub.x1; xx += jarak) glif(view.X(xx), view.Z(z), (st.arah || 1) < 0 ? Math.PI : 0, 9); }
          ctx.restore();
        }
        teks(T(b.seriR ? 'lubang air baku tanpa pintu (banjir lewat pelimpah)' : 'lubang dasar (air waduk keluar lewat sini)'), lub.x0 + 0.55 * (lub.x1 - lub.x0), lub.z1 + 0.35, '#1d2733', 'center');
        partikelBendungan(air, dt);
      }
    }
    if (b.jenis === 'floodway') gambarFloodway(air);
    if (['bendung', 'sabo', 'checkdam', 'bendungan'].includes(b.jenis) && air.Q !== undefined) { // kotak panah debit (digambar belakangan) agar label ukuran menghindarinya
      const zh = Math.max(zAt(air.W, view.x0 + 1, 'r'), 0), X = view.X(view.x0 + (view.x1 - view.x0) * 0.015), Z = view.Z(Math.max(0.4, zh * (b.jenis === 'bendungan' ? 0.28 : 0.45)));
      ctx.font = '600 12px Segoe UI, Arial'; const w = ctx.measureText(T(b.jenis === 'bendungan' ? 'air masuk' : 'debit') + ' ' + fmt(air.Q, 1) + ' m³/s').width; labelAdegan.push({ x: X - 4, y: Z - 28, w: Math.max(w + 12, 50), h: 40 });
      if (b.jenis === 'bendungan' && air.O !== undefined) { const xo = view.x1 - (view.x1 - view.x0) * 0.2, zt = zAt(air.W, xo, 'r'), Xo = view.X(xo), Zo = view.Z((zt > -90 ? zt : 0) + 1.6); const wo = ctx.measureText(T('air keluar') + ' ' + fmt(air.O, 1) + ' m³/s').width; labelAdegan.push({ x: Xo - 4, y: Zo - 28, w: Math.max(wo + 12, 50), h: 40 }); }
    }
    gambarUkuran(air, tepiZ);
    if (b.jenis === 'kolam') { const ms = num(st.geo.ekstra['mercu pelimpah']); }

    // sumbu tinggi
    ctx.fillStyle = '#4a5663'; ctx.font = '11px Segoe UI, Arial'; ctx.textAlign = 'right';
    const langkah = niceStep((view.z1 - view.z0) / 6);
    for (let z = Math.ceil(view.z0 / langkah) * langkah; z <= view.z1; z += langkah) {
      const Y = view.Z(z); ctx.fillText(fmt(z, langkah < 1 ? 1 : 0), view.pad.l - 6, Y + 4);
      ctx.strokeStyle = 'rgba(0,0,0,.07)'; ctx.beginPath(); ctx.moveTo(view.pad.l, Y); ctx.lineTo(W - view.pad.r, Y); ctx.stroke();
    }
    ctx.save(); ctx.translate(12, H / 2); ctx.rotate(-Math.PI / 2); ctx.textAlign = 'center'; ctx.fillText(T('tinggi dari dasar sungai (m)'), 0, 0); ctx.restore();
    // skala jarak
    const sk = niceStep((view.x1 - view.x0) / 5);
    const xA = view.X(view.x1) - sk * view.sx - 4; const yA = H - 10;
    ctx.fillStyle = '#1d2733'; ctx.fillRect(xA, yA - 3, sk * view.sx, 4); ctx.textAlign = 'center'; ctx.fillText(fmt(sk, 0) + ' m', xA + sk * view.sx / 2, yA - 7);
    if (['bendung', 'sabo', 'checkdam', 'bendungan'].includes(b.jenis) && air.Q !== undefined) {
      const zh = Math.max(zAt(air.W, view.x0 + 1, 'r'), 0); const span = view.x1 - view.x0;
      panahDebit(view.x0 + span * 0.015, Math.max(0.4, zh * (b.jenis === 'bendungan' ? 0.28 : 0.45)), air.Q, T(b.jenis === 'bendungan' ? 'air masuk' : 'debit'));
      if (b.jenis === 'bendungan' && air.O !== undefined) { const xo = view.x1 - span * 0.2; const zt = zAt(air.W, xo, 'r'); panahDebit(xo, (zt > -90 ? zt : 0) + 1.6, air.O, T('air keluar')); }
    }
    if (b.jenis !== 'kolam' && b.jenis !== 'tanggul') { ctx.textAlign = 'left'; ctx.fillText(T('← hulu'), view.pad.l + 4, H - 8); ctx.textAlign = 'right'; ctx.fillText(b.jenis === 'floodway' ? T('laut →') : T('hilir →'), xA - 12, H - 8); }

    if (meluap) { ctx.fillStyle = 'rgba(198,40,40,.9)'; ctx.font = 'bold 15px Segoe UI, Arial'; ctx.textAlign = 'right'; ctx.fillText('MELUAP', W - 16, 24); }
    else if (darurat) { ctx.font = 'bold 14px Segoe UI, Arial'; const tb = T('RUAS PELIMPAH DARURAT BEKERJA'), wb = ctx.measureText(tb).width; let yb = 24; // turun bila menimpa label lain
      for (let k = 0; k < 4 && labelAdegan.some((o) => W - 16 - wb < o.x + o.w && o.x < W - 16 && yb - 13 < o.y + o.h && o.y < yb + 3); k++) yb += 20;
      ctx.lineWidth = 3; ctx.strokeStyle = 'rgba(255,255,255,.9)'; ctx.textAlign = 'right'; ctx.strokeText(tb, W - 16, yb); ctx.fillStyle = 'rgba(230,81,0,.95)'; ctx.fillText(tb, W - 16, yb); }
    $('kInfo').textContent = air.info + (air.tingkat !== undefined && b.jenis !== 'floodway' ? '. ' + TF('Muka air tertinggi {0} m', fmt(air.tingkat, 2)) : '');
    statusLuap(air, tepiZ, meluap);
    gambarGrafik();
  }
  // ---------- animasi inlet / outlet kolam ----------
  // bentuk dan hidraulika dari kolom tabel A 20_CFD_KONTROL yang dipilih Excel 18 'Pilihan CFD' (rumus tabel B lembar 20),
  // debit saat itu dari penelusuran kolam: inlet = debit masuk, outlet = debit keluar
  function bagKolam(b) { return (st.bagKolam || {})[b.id] || 'ko'; }
  function gambarBagianKolam(dt, air) {
    const b = st.b, bag = bagKolam(b), K = kolomBagian(b, bag); if (!K || K.ci < 0) return false;
    const A0 = tabelA(K.ci), ser = st.ser; const Qs = bag === 'in' ? ser.I : ser.O; if (!Qs || !Qs.length) return false;
    const Qmaks = Math.max(...Qs), Qd = isFinite(A0.Q25) && A0.Q25 > 0 ? A0.Q25 : Qmaks; const Q = Math.max(0, interp(Qs, st.t));
    const hid = (q) => { const A = Object.assign({}, A0); A.Q25 = Math.max(q, 0.02 * Math.max(Qd, Qmaks, 0.1)); return CFD.tabelB(A, '25').S; };
    const S0 = hid(Math.max(Qd, Qmaks)), S = hid(Q), gs = S0.xu - S.xu; // bentuk tetap dari debit terbesar, muka air dari debit saat itu (digeser agar tubuh berimpit)
    const W = kan.clientWidth, H = kan.clientHeight; ctx.clearRect(0, 0, W, H); labelAdegan = [];
    const lang = ctx.createLinearGradient(0, 0, 0, H); lang.addColorStop(0, '#dcecf9'); lang.addColorStop(1, '#f4f8fb'); ctx.fillStyle = lang; ctx.fillRect(0, 0, W, H);
    const pad = { l: 46, r: 14, t: 34, b: 28 }, x0 = 0, x1 = S0.Lx, z0 = S0.zbot, z1 = S0.ztop + 0.25 * (S0.ztop - S0.zbot);
    const sx = (W - pad.l - pad.r) / (x1 - x0), sz = (H - pad.t - pad.b) / (z1 - z0); const X = (x) => pad.l + (x - x0) * sx, Z = (z) => H - pad.b - (z - z0) * sz;
    view = { x0, x1, z0, z1, W, H, pad, sx, sz, X, Z };
    const tr = (x) => (x < S0.xu ? -99 : x < S0.xu + S0.mu * S0.Hb ? (x - S0.xu) / Math.max(S0.mu, 1e-6) : x <= S0.xc2 ? S0.Hb : S0.Hb - (x - S0.xc2) / Math.max(S0.md, 1e-6));
    const zb = (x) => (x < S0.xu ? 0 : x < S0.xt ? Math.min(Math.max(tr(x), -S0.Ds), S0.hn) : x < S0.xt + S0.Ls ? -S0.Ds : x < S0.xt + S0.Ls + 2 * S0.dx ? -S0.Ds + S0.an : 0);
    const PX = S.PX.map((p) => p + gs), datar = S.tipe === 4 && isFinite(air.tingkat); // mulut masuk kolam: muka air datar setinggi muka kolam saat itu (penelusuran Excel 08)
    const kering = !datar && Q < 0.005 * Math.max(Qmaks, 0.1), zAmbang = S0.tipe === 1 ? S0.Hb : S0.hn; // belum ada aliran: air hulu di bawah ambang, hilir hanya genangan kolam olak
    // outlet bermercu: muka air hulu = muka air kolam hasil penelusuran Excel 08 (bukan dari rumus pelimpah saja), sebab Kolam 1 juga punya celah dasar
    const bc = celahDasarKolam(b), ma = bag === 'ou' && S0.tipe === 1 && isFinite(air.tingkat) ? air.tingkat : NaN, diBawah = isFinite(ma) && ma <= S0.Hb + 0.01;
    const zMa = (x, v) => { if (!isFinite(ma)) return v; if (x <= PX[1]) return ma; if (diBawah) return x < S0.xt ? -99 : !(bc > 0 && !kering) ? -99 : x < PX[3] ? S.PZ[3] : v; /* pancaran celah masuk kolam olak di kaki hilir */ if (x < PX[2]) { const f = (x - PX[1]) / Math.max(0.01, PX[2] - PX[1]); return ma + (Math.min(ma, S.PZ[2]) - ma) * f; } return v; };
    const zs = (x) => { if (isFinite(ma) && diBawah && x <= S0.xu + S0.mu * S0.Hb) return Math.max(zb(x) + 0.03, ma);
      if (isFinite(ma) && diBawah && x >= S0.xt - 1e-6 && x <= S0.xt + S0.Ls && !(bc > 0 && !kering)) return Math.max(zb(x) + 0.03, -S0.Ds + S0.an);
      if (kering && isFinite(ma) && ma > S0.Hb + 0.01) return Math.max(zb(x) + 0.03, ma); // mercu tenggelam: muka hilir setinggi muka kolam, belum ada aliran keluar (Excel revisi: outlet tenggelam oleh sungai)
      if (kering && isFinite(ma) && x < S0.xu + S0.mu * zAmbang) return Math.max(zb(x) + 0.03, ma);
      if (kering) return x < S0.xu + S0.mu * zAmbang ? Math.max(zb(x) + 0.03, zAmbang - 0.15) : x >= S0.xt - 1e-6 && x <= S0.xt + S0.Ls ? Math.max(zb(x) + 0.03, -S0.Ds + S0.an) : zb(x) + 0.03;
      const v = datar ? air.tingkat : Math.min(S.tipe === 3 && x > PX[1] && x < PX[2] ? S0.hn + S.Cc * S.bo : 9999, interpMatchKolam(PX, S.PZ, x)); return Math.max(zb(x) + 0.03, zMa(x, v)); };
    const n = 240, xs = [...Array(n + 1)].map((_, k) => x0 + (x1 - x0) * k / n);
    const isiPola = (g) => pola[g] || WARNA[g];
    // air, tanah, tubuh bangunan
    ctx.beginPath(); xs.forEach((x, k) => (k ? ctx.lineTo(X(x), Z(zs(x))) : ctx.moveTo(X(x), Z(zs(x))))); for (let k = n; k >= 0; k--) ctx.lineTo(X(xs[k]), Z(zb(xs[k]))); ctx.closePath(); ctx.fillStyle = WARNA.air; ctx.fill();
    ctx.beginPath(); xs.forEach((x, k) => (k ? ctx.lineTo(X(x), Z(zb(x))) : ctx.moveTo(X(x), Z(zb(x))))); ctx.lineTo(X(x1), H); ctx.lineTo(X(x0), H); ctx.closePath(); ctx.fillStyle = isiPola('tanah'); ctx.fill();
    ctx.save(); ctx.beginPath(); ctx.rect(X(S0.xu - S0.dx), 0, X(S0.xt + S0.Ls + 3 * S0.dx) - X(S0.xu - S0.dx), H); ctx.clip();
    ctx.beginPath(); xs.forEach((x, k) => (k ? ctx.lineTo(X(x), Z(zb(x))) : ctx.moveTo(X(x), Z(zb(x))))); ctx.lineTo(X(x1), Z(S0.zbot)); ctx.lineTo(X(x0), Z(S0.zbot)); ctx.closePath(); ctx.fillStyle = isiPola('beton'); ctx.fill(); ctx.restore();
    if (S0.bo > 0) { const zo = S0.hn + S0.bo, xa = S0.xu + S0.mu * zo, xb = S0.xc2 + S0.md * Math.max(0, S0.Hb - zo); ctx.beginPath(); ctx.moveTo(X(xa), Z(zo)); for (let k = 0; k <= 60; k++) { const x = xa + (xb - xa) * k / 60; ctx.lineTo(X(x), Z(Math.max(zo, Math.min(z1, tr(x))))); } ctx.lineTo(X(xb), Z(zo)); ctx.closePath(); ctx.fillStyle = isiPola('beton'); ctx.fill(); }
    ctx.beginPath(); xs.forEach((x, k) => (k ? ctx.lineTo(X(x), Z(zs(x))) : ctx.moveTo(X(x), Z(zs(x))))); ctx.strokeStyle = '#0b4f8a'; ctx.lineWidth = 1.6; ctx.stroke();
    // gulungan loncatan hidrolik di kolam olak (titik muka air 20_CFD_KONTROL: y1 di kaki, naik ke y2), skematis
    const loncat = !kering && !datar && S0.tipe !== 4 && S.y2 > S.y1 + 0.05; let R = null;
    if (loncat) { const xr0 = PX[4], xr1 = Math.min(S0.xt + S0.Ls - 0.2, xr0 + Math.max(PX[5] - PX[4], 0.3 * S0.Ls)), cx = (xr0 + xr1) / 2, a = (xr1 - xr0) / 2, zsR = zs(cx), dd = zsR - zb(cx);
      if (a * sx > 10 && dd * sz > 10) { const bz = Math.max(4 / sz, Math.min(0.32 * dd, 0.55 * a * sx / sz)); R = { xP: xr0, cx, a, bz, cz: Math.max(zb(cx) + bz + 0.05 * dd, zsR - bz - 0.06 * dd) }; } }
    const dalamR = (x, z) => R && ((x - R.cx) / R.a) ** 2 + ((z - R.cz) / R.bz) ** 2 < 1.1;
    // butir air hanyut (kecepatan = debit satuan / kedalaman), tetap mengalir saat banjir dijeda; garis pendek searah lintasan, tiap butir keenam berupa panah arah aliran
    st.partBag = st.partBag || []; const qs = Q / Math.max(1, S0.Bq), kini = jamVis, dts = st.partT !== undefined && kini >= st.partT ? Math.min(0.4, (kini - st.partT) / 1000) : 0; st.partT = kini;
    const maju = dts * 2.5; // detik layar × 2,5 (gerak butir hanya penanda arah dan cepat lambatnya), ikut pilihan kecepatan
    while (st.partBag.length < 160) st.partBag.push({ x: x0 + Math.random() * (x1 - x0), o: 0.08 + 0.84 * Math.random(), c: 0.75 + 0.5 * Math.random(), k: st.partBag.length });
    const dm = 3 / sx; ctx.strokeStyle = 'rgba(255,255,255,.95)'; ctx.lineCap = 'round';
    for (const p of st.partBag) { const d = zs(p.x) - zb(p.x); if (d < 0.05) { p.x = x0 + Math.random() * 0.1 * (x1 - x0); continue; } const v = kering ? 0 : qs / d; p.x += Math.min(30, v) * maju * (p.c || 1); if (p.x > x1 - dm) { p.x = x0 + Math.random() * 0.05 * (x1 - x0); p.o = 0.08 + 0.84 * Math.random(); continue; }
      if (kering) continue; const zz = zb(p.x) + p.o * (zs(p.x) - zb(p.x)); if (dalamR(p.x, zz)) continue;
      const z2 = zb(p.x + dm) + p.o * Math.max(0, zs(p.x + dm) - zb(p.x + dm)), ang = Math.atan2(Z(z2) - Z(zz), X(p.x + dm) - X(p.x));
      ctx.globalAlpha = Math.max(0, Math.min(1, (p.x - x0) / (0.06 * (x1 - x0)), (x1 - p.x) / (0.06 * (x1 - x0))));
      if (p.k % 6 === 0) { ctx.lineWidth = 1.6; glif(X(p.x), Z(zz), ang, Math.max(6, Math.min(14, 5 + v))); } else { const Lg = Math.min(9, 2.5 + v * 1.1); ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(X(p.x) - Math.cos(ang) * Lg, Z(zz) - Math.sin(ang) * Lg); ctx.lineTo(X(p.x), Z(zz)); ctx.stroke(); } }
    ctx.globalAlpha = 1; ctx.lineCap = 'butt';
    if (R) { const tR = jamVis / 1000, wR = 1.4 + Math.min(2, qs / Math.max(0.05, S.y1) / 8), pR = (th) => [X(R.cx + R.a * Math.cos(th)), Z(R.cz + R.bz * Math.sin(th))]; // berputar: permukaan ke hulu, dasar ke hilir
      ctx.save(); ctx.shadowColor = 'rgba(0,40,80,.5)'; ctx.shadowBlur = 3; ctx.setLineDash([5, 4]); ctx.strokeStyle = 'rgba(255,255,255,.7)'; ctx.lineWidth = 1.2; ctx.beginPath();
      for (let k = 0; k <= 48; k++) { const [a1, b1] = pR(2 * Math.PI * k / 48); k ? ctx.lineTo(a1, b1) : ctx.moveTo(a1, b1); } ctx.stroke(); ctx.setLineDash([]);
      for (let k = 0; k < 18; k++) { const th = tR * wR + 2 * Math.PI * k / 18;
        if (k % 3 === 0) { const [a1, b1] = pR(th); ctx.strokeStyle = '#fff'; ctx.lineWidth = 1.8; glif(a1, b1, Math.atan2(-R.bz * Math.cos(th) * sz, -R.a * Math.sin(th) * sx), 9); }
        else for (let e = 0; e < 3; e++) { const [a1, b1] = pR(th - e * 0.07); ctx.fillStyle = 'rgba(255,255,255,' + (0.85 - 0.25 * e) + ')'; ctx.beginPath(); ctx.arc(a1, b1, 2.1 - 0.5 * e, 0, 7); ctx.fill(); } }
      ctx.shadowBlur = 0; const xa = R.xP - 0.15 * R.a, xb = R.cx + 0.9 * R.a;
      for (let k = 0; k < 22; k++) { const ph = jamVis / 900 + acakT(k, 7) * 6.28, fx = (acakT(k, 11) + jamVis / 7000 * (0.4 + 0.6 * acakT(k, 3))) % 1, x = xa + fx * (xb - xa), z = zs(x) - Math.min(0.6 * R.bz, 6 / sz) * (0.3 + 0.7 * acakT(k, 5)) * (0.5 + 0.5 * Math.sin(ph));
        ctx.fillStyle = 'rgba(255,255,255,' + ((0.35 + 0.5 * (0.5 + 0.5 * Math.sin(ph * 1.4 + k))) * Math.min(1, fx / 0.15, (1 - fx) / 0.15)).toFixed(3) + ')'; ctx.beginPath(); ctx.arc(X(x), Z(z), 1.4 + 3 * (0.5 + 0.5 * Math.sin(ph * 0.8 + 2 * k)), 0, 7); ctx.fill(); }
      ctx.restore(); }
    // sumbu dan label
    ctx.fillStyle = '#4a5663'; ctx.font = '11px Segoe UI, Arial'; ctx.textAlign = 'right'; const lk = niceStep((z1 - z0) / 5); for (let z = Math.ceil(z0 / lk) * lk; z <= z1; z += lk) ctx.fillText(fmt(z, lk < 1 ? 1 : 0), pad.l - 6, Z(z) + 4);
    ctx.textAlign = 'left'; ctx.fillText(T(bag === 'in' ? '← dari sungai' : '← dari kolam'), pad.l + 4, H - 8); ctx.textAlign = 'right'; ctx.fillText(T(bag === 'in' ? 'ke kolam →' : 'ke sungai hilir →'), W - pad.r - 4, H - 8);
    const tulis = (t, x, y, al, w) => { ctx.font = '600 12px Segoe UI, Arial'; ctx.textAlign = al || 'left'; const lw = ctx.measureText(t).width; labelAdegan.push({ x: (al === 'center' ? x - lw / 2 : al === 'right' ? x - lw : x) - 2, y: y - 12, w: lw + 4, h: 15 }); ctx.lineWidth = 3; ctx.strokeStyle = 'rgba(255,255,255,.92)'; ctx.strokeText(t, x, y); ctx.fillStyle = w || '#1d2733'; ctx.fillText(t, x, y); };
    const zh = zs(x0 + 1), zt = zs(x1 - 1);
    tulis(TF('muka air hulu {0} m', fmt(zh, 2)), X(x0) + 6, Z(zh) - 6, 'left', '#0b4f8a'); tulis(TF('hilir {0} m', fmt(zt, 2)), X(x1) - 6, Z(zt) - 6, 'right', '#0b4f8a');
    const zLb = S0.Hb < z1 - 0.15 * (z1 - z0) ? S0.Hb : z1 - 0.3 * (z1 - z0); tulis(T(K.nm), X((S0.xu + S0.xc2) / 2), Z(zLb) - (S0.Hb < z1 - 0.15 * (z1 - z0) ? 10 : -4), 'center');
    if (S0.bo > 0) { const tl = TF('lubang / pipa {0} m', fmt(S0.bo, 2)); ctx.font = '600 12px Segoe UI, Arial'; ctx.textAlign = 'center'; ctx.lineWidth = 3; ctx.strokeStyle = 'rgba(11,40,70,.85)'; const lx = X((S0.xu + S0.mu * S0.hn + S0.xc2) / 2), ly = Z(S0.hn + S0.bo / 2) + 4; ctx.strokeText(tl, lx, ly); ctx.fillStyle = '#fff'; ctx.fillText(tl, lx, ly); }
    if (kering) tulis(T(isFinite(ma) && ma > S0.Hb + 0.01 ? 'mercu tenggelam oleh muka sungai: belum ada aliran keluar dari kolam' : 'belum ada aliran pada saat ini'), X((x0 + x1) / 2), pad.t + 18, 'center', '#b3261e');
    else if (isFinite(ma) && bc > 0) tulis(TF(diBawah ? 'muka air kolam di bawah mercu: air keluar lewat celah dasar selebar {0} m (di samping potongan ini)' : 'air keluar di atas mercu dan lewat celah dasar selebar {0} m', fmt(bc, 1)), X((x0 + x1) / 2), pad.t + 18, 'center', '#0b4f8a');
    else if (isFinite(ma) && diBawah) tulis(T('muka air kolam di bawah mercu: belum ada air yang melimpas'), X((x0 + x1) / 2), pad.t + 18, 'center', '#0b4f8a');
    panahDebit(x0 + (x1 - x0) * 0.015, Math.max(0.3, (zh - zb(x0 + 1)) * 0.45), Q, T(bag === 'in' ? 'debit masuk' : 'debit keluar'));
    if ($('cekUkuran').checked || $('cekMukaAir').checked) { // ukuran gaya gambar kerja: merah = bangunan (kolom 20_CFD_KONTROL), biru = muka air saat ini
      const U = [], pxm = 1 / sx, pzm = 1 / sz, kk = /^Q\d+$/.test(ser.kunci || '') ? ' ' + ser.kunci : '', xLp = S0.xt + S0.Ls;
      const dv = (lab, x, za, zb2, warna) => { if ([x, za, zb2].every(isFinite) && zb2 - za > 0.05) U.push({ lab, x1: x, z1: za, x2: x, z2: zb2, n: zb2 - za, sat: 'm', arah: 'v', warna }); };
      const dh = (lab, xa, xb, z, warna) => { if ([xa, xb, z].every(isFinite) && xb - xa > 0.05) U.push({ lab, x1: xa, z1: z, x2: xb, z2: z, n: xb - xa, sat: 'm', arah: 'h', warna }); };
      if ($('cekUkuran').checked) {
        if (S0.tipe === 3 || S0.bo > 0) { dv('tinggi ambang lubang', S0.xu - 14 * pxm, 0, S0.hn); dv('tinggi lubang', S0.xu - 14 * pxm, S0.hn, S0.hn + S0.bo); dv('tinggi bangunan', S0.xc2 + 12 * pxm, 0, S0.Hb); }
        else dv(S0.tipe === 4 ? 'tinggi bangunan' : 'tinggi mercu', S0.xu - 14 * pxm, 0, S0.Hb);
        if (S0.tipe !== 4) dh('lebar mercu', S0.xu + S0.mu * S0.Hb, S0.xc2, S0.Hb - 12 * pzm); // di bawah mercu: di atasnya ada nama bangunan
        if (S0.Ls > 0.5 && S0.tipe !== 4) { dh('panjang kolam olak', S0.xt, xLp, -S0.Ds - 16 * pzm); dv('penurunan lantai kolam olak', S0.xt + 10 * pxm, -S0.Ds, 0); if (S0.an > 0.05) dv('tinggi ambang akhir', xLp + 2 * S0.dx + 10 * pxm, -S0.Ds, -S0.Ds + S0.an); }
      }
      if ($('cekMukaAir').checked && !kering) {
        if (S0.tipe === 1 && zh > S0.Hb + 0.05) dv(T('tinggi air di atas mercu') + kk, Math.min(PX[1], S0.xu + S0.mu * S0.Hb - 8 * pxm), S0.Hb, zh, BIRU_UKUR); // diukur di hulu mercu, sebelum muka air turun (seperti H1 Excel)
        dv(T('kedalaman air hulu') + kk, X(x0) < 0 ? x0 : x0 + 40 * pxm, zb(x0 + 40 * pxm), zh, BIRU_UKUR);
        if (loncat) { dv(T('y₁ kedalaman masuk kolam olak') + kk, PX[3] + 6 * pxm, -S0.Ds, -S0.Ds + S.y1, BIRU_UKUR); dv(T('y₂ kedalaman konjugasi') + kk, Math.min(xLp - 20 * pxm, PX[5] + 8 * pxm), -S0.Ds, -S0.Ds + S.y2, BIRU_UKUR); } // nilai 20_CFD_KONTROL, sama dengan teks info
        dv(T('kedalaman air hilir') + kk, x1 - 30 * pxm, zb(x1 - 30 * pxm), zt, BIRU_UKUR);
      }
      gambarUkuranExcel(U, null);
    }
    const tepiZ = st.tepiDesain !== null ? st.tepiDesain + (st.tepi[b.id] || 0) : null, meluap = tepiZ !== null && air.tingkat > tepiZ + (st.tgUtama || 0) + 1e-6;
    $('kInfo').textContent = TF('{0}: debit {1} m³/s (terbesar {2} m³/s). Muka air kolam saat ini {3} m', T(K.nm), fmt(Q, 1), fmt(Qmaks, 1), fmt(air.tingkat, 2)) + (loncat ? '. ' + TF('Loncatan air di kolam olak: kedalaman masuk {0} m, kedalaman konjugasi {1} m (20_CFD_KONTROL)', fmt(S.y1, S.y1 < 0.1 ? 3 : 2), fmt(S.y2, 2)) : '');
    $('pGambar').textContent = T(bag === 'in' ? 'Potongan memanjang bagian masuk (inlet) kolam.' : 'Potongan memanjang bagian keluar (outlet) kolam.') + ' ' + (K.teks ? K.teks + '. ' : '') + TF(ser.revisi ? 'Bentuk dan hidraulika dari kolom "{0}" lembar 20_CFD_KONTROL (Excel 18 Pilihan CFD), debit dari penelusuran kolam Excel desain akhir (DATA_PENELUSURAN).' : 'Bentuk dan hidraulika dari kolom "{0}" lembar 20_CFD_KONTROL (Excel 18 Pilihan CFD), debit dari penelusuran kolam Excel 08.', K.nm);
    $('legenda').innerHTML = ['air', 'beton', 'tanah'].map((g) => '<span><i style="background:' + WARNA[g] + '"></i>' + T(NAMA_LAPIS[g]) + '</span>').join('') + '<span><i style="background:#fff;border:1px solid #9aa1a8"></i>' + T('arah aliran') + '</span>';
    statusLuap(air, tepiZ, meluap); gambarGrafik(); return true;
  }
  function celahDasarKolam(b) { // lebar celah dasar (Excel 08 langkah 1, kolom bangunan), 0 bila tidak ada
    const G = window.WB['08_KOLAM'] || []; for (let r = 0; r < 40; r++) { const t = String((G[r] || [])[0] || ''); if (/^Lebar celah dasar/.test(t)) { const v = num(book.A('08_KOLAM', b.kol + (r + 1))); return isFinite(v) ? v : 0; } } return 0; }
  function interpMatchKolam(PX, PZ, x) { let k = 0; for (let i = 0; i < 8; i++) if (PX[i] <= x) k = i; else break; const k2 = Math.min(7, k + 1); const f = Math.min(1, Math.max(0, (x - PX[k]) / Math.max(0.001, PX[k2] - PX[k]))); return PZ[k] + (PZ[k2] - PZ[k]) * f; }
  function isiBagianKolam() {
    const b = st.b, ada = b.jenis === 'kolam' && !!kolomBagian(b, 'in'); $('kotakBagianKolam').hidden = !ada; if (!ada) return;
    const box = $('pilihBagianKolam'); box.innerHTML = ''; const aktif = bagKolam(b);
    [['ko', 'Kolam', 'potongan melintang tampungan'], ['in', 'Inlet', 'bagian masuk'], ['ou', 'Outlet', 'bagian keluar']].forEach(([k, t, ket]) => {
      const bt = document.createElement('button'); bt.innerHTML = '<b>' + T(t) + '</b><span class="kecil">' + T(ket) + '</span>'; if (k === aktif) bt.classList.add('aktif');
      bt.onclick = () => { st.bagKolam = st.bagKolam || {}; st.bagKolam[b.id] = k; st.partBag = []; isiBagianKolam(); if (k === 'ko') { hitungView(); legenda(); $('pGambar').textContent = T(JENIS[tipe(b)].gambar); } gambar(0); };
      box.appendChild(bt);
    });
  }
  // ---------- garis ukuran (dimensi) ----------
  function dimV(x, za, zb, label, warna) {
    if (!(isFinite(za) && isFinite(zb)) || Math.abs(zb - za) < 0.05) return;
    const X = view.X(x), A = view.Z(za), B = view.Z(zb); ctx.strokeStyle = warna || '#b3261e'; ctx.fillStyle = ctx.strokeStyle; ctx.lineWidth = 1;
    ctx.beginPath(); ctx.moveTo(X, A); ctx.lineTo(X, B); ctx.moveTo(X - 5, A); ctx.lineTo(X + 5, A); ctx.moveTo(X - 5, B); ctx.lineTo(X + 5, B); ctx.stroke();
    for (const [y, d] of [[A, za < zb ? -1 : 1], [B, za < zb ? 1 : -1]]) { ctx.beginPath(); ctx.moveTo(X, y); ctx.lineTo(X - 3, y + 6 * d); ctx.lineTo(X + 3, y + 6 * d); ctx.fill(); }
    const kiri = X > view.W - 150; const tx = kiri ? X - 6 : X + 6;
    ctx.save(); ctx.font = '600 11.5px Segoe UI, Arial'; ctx.textAlign = kiri ? 'right' : 'left'; ctx.lineWidth = 3; ctx.strokeStyle = 'rgba(255,255,255,.9)'; ctx.strokeText(label, tx, (A + B) / 2 + 4); ctx.fillStyle = warna || '#b3261e'; ctx.fillText(label, tx, (A + B) / 2 + 4); ctx.restore();
  }
  function dimH(xa, xb, z, label, warna) {
    if (!(isFinite(xa) && isFinite(xb)) || Math.abs(xb - xa) < 0.05) return;
    const A = view.X(xa), B = view.X(xb), Y = view.Z(z); ctx.strokeStyle = warna || '#b3261e'; ctx.fillStyle = ctx.strokeStyle; ctx.lineWidth = 1;
    ctx.beginPath(); ctx.moveTo(A, Y); ctx.lineTo(B, Y); ctx.moveTo(A, Y - 5); ctx.lineTo(A, Y + 5); ctx.moveTo(B, Y - 5); ctx.lineTo(B, Y + 5); ctx.stroke();
    ctx.beginPath(); ctx.moveTo(A, Y); ctx.lineTo(A + 6, Y - 3); ctx.lineTo(A + 6, Y + 3); ctx.fill(); ctx.beginPath(); ctx.moveTo(B, Y); ctx.lineTo(B - 6, Y - 3); ctx.lineTo(B - 6, Y + 3); ctx.fill();
    ctx.save(); ctx.font = '600 11.5px Segoe UI, Arial'; ctx.textAlign = 'center'; ctx.lineWidth = 3; ctx.strokeStyle = 'rgba(255,255,255,.9)'; ctx.strokeText(label, (A + B) / 2, Y - 5); ctx.fillStyle = warna || '#b3261e'; ctx.fillText(label, (A + B) / 2, Y - 5); ctx.restore();
  }
  const m2 = (v) => fmt(v, 2) + ' m';
  // ukuran dari Excel (blok 'ukuran' tiap panel 90_BANTU_GAMBAR): garis ukur, garis bantu ke bangunan, label tanpa tumpang tindih
  function gambarUkuranExcel(U, tepiZ) {
    const kotak = labelAdegan.slice(); const merah0 = '#b3261e'; let merah = merah0;
    const ki = $('kInfo'); if (ki && ki.textContent && ki.offsetParent) { const rc = kan.getBoundingClientRect(), rk = ki.getBoundingClientRect(); kotak.push({ x: rk.left - rc.left - 3, y: rk.top - rc.top - 3, w: rk.width + 6, h: rk.height + 6 }); } // kotak info di pojok kiri atas
    let milik = null; // garis ukur milik label yang sedang ditaruh (boleh bersinggungan)
    const bebas = (r) => !kotak.some((q) => q.u !== milik && r.x < q.x + q.w && r.x + r.w > q.x && r.y < q.y + q.h && r.y + r.h > q.y);
    // label ukuran gaya gambar kerja: di samping garis (tidak di atasnya), dicari tempat bebas label dan garis lain; bila penuh, digeser keluar dengan garis penunjuk
    const label = (u, isi) => {
      ctx.font = '600 11px Segoe UI, Arial';
      const pisah = isi.length > 24 && / = /.test(isi) ? [isi.slice(0, isi.indexOf(' = ')), isi.slice(isi.indexOf(' = ') + 1)] : [isi]; // label panjang: dua baris
      const w = Math.max(...pisah.map((t) => ctx.measureText(t.replace('_', '')).width)) + 6, h = pisah.length * 13 + 3;
      const A = [view.X(u.x1), view.Z(u.z1)], B = [view.X(u.x2), view.Z(u.z2)], M = [(A[0] + B[0]) / 2, (A[1] + B[1]) / 2];
      const dalam = (r) => r.x >= view.pad.l + 2 && r.x + r.w <= view.W - 4 && r.y >= 4 && r.y + r.h <= view.H - 18;
      const calon = [];
      if (u.arah === 'v') { const y0 = Math.min(A[1], B[1]), y1 = Math.max(A[1], B[1]); for (const t of [0.5, 0.3, 0.7, 0.15, 0.85]) { const yc = y0 + (y1 - y0) * t - h / 2; calon.push({ x: A[0] + 5, y: yc }, { x: A[0] - 5 - w, y: yc }); } }
      else if (u.arah === 't') { for (const dy of [0, -14, 14, -28, 28]) calon.push({ x: A[0] - w / 2, y: A[1] - 11 + dy }); }
      else { const x0 = Math.min(A[0], B[0]), x1 = Math.max(A[0], B[0]); for (const t of [0.5, 0.3, 0.7, 0.15, 0.85]) { const xc = x0 + (x1 - x0) * t - w / 2; calon.push({ x: xc, y: A[1] - 3 - h }, { x: xc, y: A[1] + 3 }); } }
      let r = null, tunjuk = false;
      const bebasLabel = (q) => !kotak.some((p) => !p.u && q.x < p.x + p.w && q.x + q.w > p.x && q.y < p.y + p.h && q.y + q.h > p.y);
      for (const uji of [bebas, bebasLabel]) { // dulu bebas label dan garis ukur lain; bila tidak ada, cukup bebas label (garis lewat di bawah latar label)
        for (const c of calon) { const q = { x: c.x, y: c.y, w, h }; if (dalam(q) && uji(q)) { r = q; break; } }
        if (!r) for (let jr = 22; jr <= 160 && !r; jr += 14) for (let k = 0; k < 12; k++) { // geser keluar melingkar
          const a = k * Math.PI / 6, q = { x: M[0] + jr * Math.cos(a) - w / 2, y: M[1] + jr * Math.sin(a) - h / 2, w, h }; if (dalam(q) && uji(q)) { r = q; tunjuk = true; break; } }
        if (r) break;
      }
      if (!r) { const c = calon[0]; r = { x: Math.max(view.pad.l + 2, Math.min(view.W - 4 - w, c.x)), y: Math.max(46, Math.min(view.H - 18 - h, c.y)), w, h }; }
      kotak.push(r);
      if (tunjuk) { const px = Math.max(r.x, Math.min(r.x + w, M[0])), py = Math.max(r.y, Math.min(r.y + h, M[1])); ctx.strokeStyle = merah; ctx.lineWidth = 0.8; ctx.setLineDash([2, 2]); ctx.beginPath(); ctx.moveTo(px, py); ctx.lineTo(M[0], M[1]); ctx.stroke(); ctx.setLineDash([]); ctx.fillStyle = merah; ctx.beginPath(); ctx.arc(M[0], M[1], 1.8, 0, 7); ctx.fill(); }
      ctx.fillStyle = 'rgba(255,255,255,.72)'; ctx.beginPath(); if (ctx.roundRect) ctx.roundRect(r.x, r.y, w, h, 2); else ctx.rect(r.x, r.y, w, h); ctx.fill();
      ctx.lineWidth = 2.5; ctx.strokeStyle = 'rgba(255,255,255,.8)'; pisah.forEach((t, k) => teksSub(ctx, t, r.x + 3, r.y + 11 + k * 13, 'left', merah));
    };
    const nil = (u) => { const lab = T(u.lab); return u.arah === 't' ? lab + (/\+$/.test(lab) ? '' : ' ') + fmt(u.n, 2) + (u.sat ? ' ' + u.sat : '') : lab + ' = ' + fmt(u.n, 2) + (u.sat ? ' ' + u.sat : ''); };
    ctx.save();
    // 1) semua garis ukur dulu, 2) baru semua label, supaya label tidak pernah tertimpa garis yang digambar belakangan
    for (const u of U) {
      if (u.arah === 't') continue;
      merah = u.warna || merah0;
      const A = [view.X(u.x1), view.Z(u.z1)], B = [view.X(u.x2), view.Z(u.z2)];
      ctx.strokeStyle = merah; ctx.fillStyle = merah; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(A[0], A[1]); ctx.lineTo(B[0], B[1]);
      if (u.arah === 'v') { for (const P of [A, B]) { ctx.moveTo(P[0] - 5, P[1]); ctx.lineTo(P[0] + 5, P[1]); } } else { for (const P of [A, B]) { ctx.moveTo(P[0], P[1] - 5); ctx.lineTo(P[0], P[1] + 5); } }
      ctx.stroke();
      const ar = (P, Q) => { const ang = Math.atan2(Q[1] - P[1], Q[0] - P[0]); ctx.beginPath(); ctx.moveTo(P[0], P[1]); ctx.lineTo(P[0] + 6 * Math.cos(ang - 0.4), P[1] + 6 * Math.sin(ang - 0.4)); ctx.lineTo(P[0] + 6 * Math.cos(ang + 0.4), P[1] + 6 * Math.sin(ang + 0.4)); ctx.fill(); };
      if (Math.hypot(B[0] - A[0], B[1] - A[1]) > 14) { ar(A, B); ar(B, A); }
      kotak.push({ x: Math.min(A[0], B[0]) - 1, y: Math.min(A[1], B[1]) - 1, w: Math.abs(B[0] - A[0]) + 2, h: Math.abs(B[1] - A[1]) + 2, u });
    }
    // label gambar yang tertimpa garis ukur: ditulis ulang di atas garis, dengan latar putih
    for (const q of labelAdegan) if (q.ul && kotak.some((k) => k.u && q.x < k.x + k.w && q.x + q.w > k.x && q.y < k.y + k.h && q.y + q.h > k.y)) {
      const [s, x, z, warna, rata, ukuran] = q.ul; ctx.fillStyle = 'rgba(255,255,255,.86)'; ctx.fillRect(q.x, q.y, q.w, q.h);
      ctx.font = (ukuran || 12) + 'px Segoe UI, Arial'; ctx.textAlign = rata || 'left'; ctx.fillStyle = warna || '#1d2733'; ctx.fillText(s, view.X(x), view.Z(z)); ctx.textAlign = 'left';
    }
    for (const u of U) {
      merah = u.warna || merah0; milik = u;
      label(u, nil(u));
    }
    milik = null;
    ctx.restore();
    if (tepiZ !== null && st.b && Math.abs(st.tepi[st.b.id] || 0) > 1e-6) dimV(view.x1 - 2, 0, tepiZ, T('tembok') + ' ' + m2(tepiZ), '#55606b'); // hanya bila tinggi tepi digeser pengguna
  }
  // tinggi air saat ini (ikut kala ulang dan waktu animasi), biru. Letak dan nama dari blok ukuran Excel (label "tinggi air ..."), nilainya dari muka air yang sedang tampil.
  const BIRU_UKUR = '#0b4f8a';
  function ukrHidup(U, air) {
    const j = st.b.jenis, W = air.Wasli || air.W, k0 = st.ser.kunci || '', kq = /^Q\d+$/.test(k0) ? k0 : '';
    const nama = (lab) => (!kq ? lab : /Q\d+/.test(lab) ? lab.replace(/Q\d+/, kq) : lab.replace(/^(tinggi air (hulu|hilir))/, '$1 ' + kq));
    const tegak = (u, zw) => (isFinite(zw) && zw > u.z1 + 0.05 ? Object.assign({}, u, { z2: zw, n: zw - u.z1, lab: nama(u.lab), warna: BIRU_UKUR }) : null);
    return U.map((u) => {
      if (u.arah === 'v' && /^tinggi air (hulu|hilir)/.test(u.lab)) return tegak(u, zAt(W, u.x1, /hulu/.test(u.lab) ? 'r' : 'l'));
      if (u.arah === 'v' && j === 'bendungan' && /^MA Q\d+/.test(u.lab)) return tegak(u, air.tingkat);
      if (u.arah === 'v' && j === 'kolam' && /^tinggi air kolam maksimum$/.test(u.lab)) { const r = tegak(u, st.zAtasMaks); if (r && kq) r.lab = u.lab + ' ' + kq; return r; } // tertinggi selama banjir kala ulang terpilih
      if (u.arah === 't' && j === 'floodway' && /^tinggi air di atas mercu inlet/.test(u.lab)) return air.zr > st.ser.zm ? Object.assign({}, u, { n: air.zr - st.ser.zm, lab: nama(u.lab), warna: BIRU_UKUR }) : null;
      if (u.arah === 't' && j === 'floodway' && /^muka sungai/.test(u.lab)) return Object.assign({}, u, { n: air.zr, lab: nama(u.lab), warna: BIRU_UKUR });
      if (u.arah === 't' && j === 'floodway' && /^muka laut/.test(u.lab)) return Object.assign({}, u, { warna: BIRU_UKUR });
      if (u.arah === 'v' && j === 'floodway' && /^timbunan di atas puncak pipa/.test(u.lab)) { // titik ukur digeser bebas: puncak luar pipa (garis a) sampai muka tanah (garis t) panel Excel 09
        const G = st.geo.L, x = isFinite(st.fwUkurX) ? st.fwUkurX : u.x1, z1 = zAt(G.a, x), z2 = zAt(G.t, x);
        return Object.assign({}, u, { x1: x, x2: x, z1, z2, n: z2 - z1, lab: TF('timbunan di atas puncak pipa pada jarak {0} m', fmt(x, 0)) });
      }
      if (j === 'floodway' && /^saluran buang/.test(u.lab) && !(u.n >= 1)) return null; // PLTMH di pantai (Excel 09 'Letak rumah PLTMH'): tanpa saluran buang
      if (/^mercu pelimpah\b/.test(u.lab) && celahRevisi(st.b)) return Object.assign({}, u, { lab: u.lab.replace(/^mercu pelimpah/, 'mercu utama pelimpah') }); // ruang banjir Excel desain akhir lembar 03: mercu di lembar 25 = mercu utama, celah setinggi MAN
      if (/^tinggi puncak tanggul di atas dasar/.test(u.lab) && !(u.n > 0.005)) return null; // bangunan tanpa tanggul (Excel: sembunyikan bila 0)
      if (/^tinggi tebing/.test(u.lab) && !(u.n > 0.005)) return null; // tebing setinggi dasar (DEM): tidak ada ukuran
      return u;
    }).filter(Boolean);
  }
  // ukuran muka air tambahan (centang "Ukuran muka air"), dihitung dari muka air yang sedang tampil: tinggi air di atas mercu, di atas mercu pelimpah, kolam saat ini, saluran
  function ukurAir(air) {
    const b = st.b, j = b.jenis, L = st.geo.L, out = [], W = air.Wasli || air.W;
    const k0 = st.ser.kunci || '', kk = /^Q\d+$/.test(k0) ? ' ' + k0 : '';
    const v = (lab, x, z1, z2) => { if (isFinite(x) && isFinite(z1) && isFinite(z2) && z2 - z1 > 0.05) out.push({ lab: T(lab) + kk, x1: x, z1, x2: x, z2, n: z2 - z1, sat: 'm', arah: 'v', warna: BIRU_UKUR }); };
    if ((j === 'bendung' || j === 'sabo' || j === 'checkdam') && L.s && W) { // diukur di tempat H1/h3 Excel (tepi hulu mercu), digeser sedikit agar tidak menimpa garis ukur desain
      const uh = (st.geo.ukr || []).find((u) => u.arah === 'v' && /^(H1|h3|h)$/.test(u.lab)), px = 9 / Math.max(1e-6, view.X(1) - view.X(0));
      if (uh) v('tinggi air di atas mercu', uh.x1 - px, uh.z1, zAt(W, uh.x1 - px));
      else { const zc = Math.max(...L.s.map((p) => p[1])), pc = L.s.filter((p) => Math.abs(p[1] - zc) < 1e-6), xc = (pc[0][0] + pc[pc.length - 1][0]) / 2; v('tinggi air di atas mercu', xc, zc, zAt(W, xc)); }
    }
    if (j === 'bendungan' && air.tingkat !== undefined) {
      const um = (st.geo.ukr || []).find((u) => u.arah === 'v' && /^mercu pelimpah/.test(u.lab)), ms = um ? um.z2 : num(st.geo.ekstra && st.geo.ekstra['mercu pelimpah']);
      const cel = celahRevisi(b), sx = Math.max(1e-6, view.X(1) - view.X(0)), xs = b.seriKol && um ? potongLereng(L.r, ms, false) : NaN;
      const xU = b.seriKol && um ? Math.min(xs - 40 / sx, Math.max((um.x1 + xs) / 2, view.x0 + 290 / sx)) : um ? um.x1 + 2 : NaN; // urugan: di waduk, di kanan label garis bantu di tepi kiri
      if (um && cel) { v('tinggi air di atas mercu utama pelimpah', xU, ms, air.tingkat); v('tinggi air di atas ambang celah', xU - 34 / sx, ms - cel.dz, air.tingkat); } // ruang banjir: celah dari MAN, mercu utama Δz di atasnya
      else if (um) v('tinggi air di atas mercu pelimpah', xU, ms, air.tingkat);
    }
    const g = L.g; if (!g || air.tingkat === undefined) return out;
    const zd = Math.min(...g.map((p) => p[1])); const xm = g.filter((p) => p[1] === zd); const xa = xm[0][0], xb = xm[xm.length - 1][0];
    if (j === 'tanggul') v('tinggi air saluran', xa + (xb - xa) * 0.68, zd, air.tingkat);
    if (j === 'kolam' && !(Math.abs((st.zAtasMaks || 0) - air.tingkat) < 0.05)) v('tinggi air kolam saat ini', xa + (xb - xa) * 0.25, zd, air.tingkat);
    return out;
  }
  function gambarUkuran(air, tepiZ) {
    const uk = $('cekUkuran').checked, ma = $('cekMukaAir').checked; // ukuran bangunan (merah) dan ukuran muka air (biru) dicentang terpisah
    if (!uk && !ma) return;
    if (st.geo.ukr && st.geo.ukr.length) { gambarUkuranExcel(ukrHidup(st.geo.ukr, air).filter((u) => (u.warna === BIRU_UKUR ? ma : uk)).concat(ma ? ukurAir(air) : []), uk ? tepiZ : null); return; }
    if (!uk) return;
    const b = st.b, j = b.jenis, L = st.geo.L; const biru = '#0b4f8a';
    if (j === 'bendung' || j === 'sabo' || j === 'checkdam') {
      const sl = L.s; const zc = Math.max(...sl.map((p) => p[1])); const zmin = Math.min(...sl.map((p) => p[1]));
      const pc = sl.filter((p) => Math.abs(p[1] - zc) < 1e-9); const xc0 = pc[0][0], xc1 = pc[pc.length - 1][0];
      const nm = j === 'bendung' ? 'p' : 'H';
      dimV(xc0 - 1.2, 0, zc, nm + ' = ' + m2(zc));
      const hulu = zAt(air.W, view.x0 + 0.5, 'r'); if (hulu > zc) dimV((xc0 + xc1) / 2, zc, hulu, 'h = ' + m2(hulu - zc), biru);
      dimH(xc0, xc1, zc - 0.06 * (view.z1 - view.z0), 'b = ' + m2(xc1 - xc0));
      // lantai peredam / kolam olak: bagian datar terendah di hilir mercu
      const bawah = []; for (let k = 0; k < sl.length; k++) if (sl[k][0] > xc1 && Math.abs(sl[k][1] - Math.min(...sl.filter((p) => p[0] > xc1).map((p) => p[1]))) < 1e-6) bawah.push(sl[k][0]);
      if (bawah.length >= 2) {
        const zl = zAt(sl, (bawah[0] + bawah[bawah.length - 1]) / 2);
        if (zl < -0.05) dimV(bawah[0] + 0.8, zl, 0, (j === 'bendung' ? 'Ds' : 'd') + ' = ' + m2(-zl));
        dimH(bawah[0], bawah[bawah.length - 1], Math.min(zl, 0) + 0.12 * (view.z1 - view.z0), 'L = ' + m2(bawah[bawah.length - 1] - bawah[0]));
      }
      dimH(sl[0][0], sl[sl.length - 1][0], view.z0 + 0.06 * (view.z1 - view.z0), T('panjang bangunan') + ' ' + m2(sl[sl.length - 1][0] - sl[0][0]), '#55606b');
      if (tepiZ !== null) dimV(view.x1 - 2, 0, tepiZ, T('tembok') + ' ' + m2(tepiZ), '#55606b');
      if (st.lind) { const d = st.lind; dimH(d.xe, d.xe + d.Lr, d.zb - d.t - 0.05 * (view.z1 - view.z0), 'Lᵣ = ' + m2(d.Lr), '#5d4037'); dimV(d.xr + 0.4, d.zb - d.t, d.zb, 't = ' + m2(d.t), '#5d4037'); }
    }
    if (st.lind && (j === 'bendungan')) { const d = st.lind; dimH(d.xe, d.xe + d.Lr, d.zb - d.t - 0.05 * (view.z1 - view.z0), 'Lᵣ = ' + m2(d.Lr), '#5d4037'); dimV(d.xr + 0.4, d.zb - d.t, d.zb, 't = ' + m2(d.t), '#5d4037'); }
    if (j === 'bendung' || j === 'sabo' || j === 'checkdam') {
    } else if (j === 'bendungan') {
      const sl = L.s; const top = Math.max(...sl.map((p) => p[1])); const xt = sl.find((p) => p[1] === top)[0];
      dimV(xt - 1.5, 0, top, 'H = ' + m2(top));
      if (st.lubang) { const l = st.lubang; dimV(l.x0 - 1.2, l.z0, l.z1, 'b = ' + m2(l.z1 - l.z0)); dimV(l.x0 - 3.2, 0, l.z0, m2(l.z0), '#55606b'); }
      const ms = num(st.geo.ekstra['mercu pelimpah']); if (isFinite(ms)) dimV(xt + 3, 0, ms, T('mercu pelimpah') + ' ' + m2(ms), '#6a1b9a');
      if (air.tingkat > 0.05) dimV(view.x0 + 3, 0, air.tingkat, T('muka air') + ' ' + m2(air.tingkat), biru);
      dimH(sl[0][0], sl[sl.length - 1][0], Math.min(...sl.map((p) => p[1])) - 1.2, T('panjang dasar') + ' ' + m2(sl[sl.length - 1][0] - sl[0][0]), '#55606b');
    } else if (j === 'kolam' || j === 'tanggul') {
      const g = L.g; const zd = Math.min(...g.map((p) => p[1])); const xm = g.filter((p) => p[1] === zd); const xa = xm[0][0], xb = xm[xm.length - 1][0];
      dimH(xa, xb, zd - 0.4, T('lebar dasar') + ' ' + m2(xb - xa));
      if (tepiZ !== null) dimV(xb + 1, zd, tepiZ, (j === 'tanggul' ? T('puncak tanggul') : T('tinggi tepi')) + ' ' + m2(tepiZ - zd));
      if (air.tingkat > zd) dimV((xa + xb) / 2, zd, air.tingkat, T('kedalaman air') + ' ' + m2(air.tingkat - zd), biru);
    } else if (j === 'floodway') {
      // floodway: ukuran dari blok ukuran Excel (panel 09)
    }
  }
  function gabungMaks(a, b) {
    const xs = [...new Set([...a.map((p) => p[0]), ...b.map((p) => p[0])])].sort((x, y) => x - y); const out = [];
    for (const x of xs) for (const s of ['l', 'r']) out.push([x, Math.max(zAt(a, x, s), Math.max(-99, zAt(b, x, s)))]);
    return out;
  }
  function gambarFloodway(air) {
    // profil memanjang Excel 09 (panel 90): muka sungai di inlet, mercu inlet, garis tekanan pada debit saat ini, muka laut dan PLTMH di outlet
    const S = st.ser, L = st.geo.L; const xa = L.t[0][0], xb = L.t[L.t.length - 1][0], d = (xb - xa) * 0.07;
    const adaUkr = !!(st.geo.ukr && st.geo.ukr.length), ukurTampil = adaUkr && $('cekUkuran').checked, airTampil = adaUkr && $('cekMukaAir').checked; // label Excel menggantikan label gambar
    garis([[xa, S.zm], [xa + d, S.zm]], '#6a1b9a', 1.4, [5, 4]); { const zp = (y) => (y - view.Z(0)) / (view.Z(1) - view.Z(0)), sungaiAtas = air.zr >= S.zm; // garis yang lebih tinggi diberi label di atasnya, yang lebih rendah di bawahnya
      if (!ukurTampil) teks(TF('mercu inlet +{0}', fmt(S.zm, 2)), xa + d + 20, sungaiAtas ? zp(view.Z(S.zm) + 16) : zp(view.Z(S.zm) - 5), '#6a1b9a', 'left', 11);
    garis([[xa, air.zr], [xa + d, air.zr]], '#0372c2', 2.4); if (!airTampil) teks(TF('muka sungai +{0}', fmt(air.zr, 2)), xa + d + 20, sungaiAtas ? zp(view.Z(air.zr) - 5) : zp(view.Z(air.zr) + 16), '#0b4f8a', 'left', 11); }
    if (air.alir && air.H) { garis(air.H, '#c62828', 2, [8, 5]); const sah = air.H.filter((p) => p[1] > -90); if (sah.length && (sah[sah.length - 1][0] - sah[0][0]) * view.sx > 180) { const q = sah[Math.round((sah.length - 1) * 0.45)]; teks(T('garis tekanan'), q[0], Math.max(q[1] + 1.2, isFinite(st.ser.zl) ? st.ser.zl + 2.6 : -99), '#c62828', 'center', 11); } }
    if (S.prof && S.prof.some((p) => p.m === 'dorong pipa')) { // ruas pipa dorong (timbunan di atas batas galian terbuka, Excel 1G): pita coklat di atas pipa, label sekali di ruas terpanjang
      const P = S.prof, tw = isFinite(S.tw) ? S.tw : 0.23, dx = P.length > 1 ? P[1].x - P[0].x : 20; let ruas = [], a0 = -1;
      for (let i = 0; i <= P.length; i++) { const ya = i < P.length && P[i].m === 'dorong pipa'; if (ya && a0 < 0) a0 = i; if (!ya && a0 >= 0) { ruas.push([a0, i - 1]); a0 = -1; } }
      for (const [i0, i1] of ruas) { const zb = (p) => p.d - tw - 0.8, Q = [[P[i0].x - dx / 2, zb(P[i0])], ...P.slice(i0, i1 + 1).map((p) => [p.x, zb(p)]), [P[i1].x + dx / 2, zb(P[i1])]]; garis(Q, '#fff', 7); garis(Q, '#4e342e', 4); } // di bawah pipa agar tidak tertutup label muka laut
      const tot = ruas.reduce((s, [i0, i1]) => s + (i1 - i0 + 1) * dx, 0), [j0, j1] = ruas.reduce((m, r) => (r[1] - r[0] > m[1] - m[0] ? r : m)), pm = P[Math.round((j0 + j1) / 2)];
      if (!ukurTampil) teks(TF('dorong pipa {0} m', fmt(tot, 0)), pm.x, pm.d - tw - 0.8 - 16 / view.sz, '#4e342e', 'center', 11);
    }
    garis([[xb - d, S.zl], [xb, S.zl]], '#00838f', 1.6, [6, 4]); if (!airTampil) teks(TF('muka laut +{0}', fmt(S.zl, 2)), xb - d - 20, S.zl + 0.9, '#00838f', 'right', 11); // bila ukuran Excel tampil, labelnya dari Excel
    // PLTMH di outlet (berputar bila ada debit)
    const xP = Math.min(isFinite(S.L) && S.L < xb ? S.L : xb - 60, xb - 18 / Math.max(1e-9, view.X(1) - view.X(0))); /* kotak PLTMH tetap utuh di tepi kanan */ const zt = zAt(L.t, xP), X = view.X(xP), Y = view.Z(zt + 3);
    ctx.fillStyle = air.alir ? '#e65100' : '#90a4ae'; ctx.fillRect(X - 14, Y - 10, 28, 20);
    if (air.alir) { ctx.strokeStyle = '#fff'; ctx.lineWidth = 2; const a = perf / 160; ctx.beginPath(); for (let k = 0; k < 3; k++) { const q = a + k * 2.094; ctx.moveTo(X, Y); ctx.lineTo(X + 8 * Math.cos(q), Y + 8 * Math.sin(q)); } ctx.stroke(); }
    { const dx = 14 / ((view.X(xb) - view.X(xa)) / (xb - xa)), mz = (view.Z(zt + 3) - 14 - view.Z(0)) / (view.Z(1) - view.Z(0)); if (!ukurTampil) teks(air.alir ? TF('PLTMH {0} kW', fmt(air.P, 0)) : T('PLTMH diam'), xP + dx, mz, air.alir ? '#e65100' : '#55606b', 'right', 11); } // rata kanan dengan kotak agar tidak terpotong tepi
  }
  function niceStep(r) { const p = Math.pow(10, Math.floor(Math.log10(r))); const f = r / p; return (f < 1.5 ? 1 : f < 3.5 ? 2 : f < 7.5 ? 5 : 10) * p; }

  function statusLuap(air, tepiZ, meluap) {
    const el = $('status'); const b = st.b; const j = b.jenis;
    let kelas = 'aman', isi = '';
    if (j === 'floodway') {
      // syarat Excel 09: tidak ada tekanan negatif, tinggi tekan di atas puncak pipa paling sedikit 2 m
      if (!air.alir) isi = T('Floodway belum menerima air: muka sungai masih di bawah mercu inlet, PLTMH diam.');
      else if (st.ser.hglR && !air.penuh) { kelas = 'aman'; isi = isFinite(air.xPenuh) ? TF('Debit floodway {0} m³/s masih di bawah kapasitas pipa {1} m³/s: ruas atas pipa mengalir tidak penuh (udara masuk lewat mulut pipa, tidak ada tekanan negatif). Pipa penuh bertekanan mulai jarak {2} m, tekanan terkecil di atas puncak pipa {3} m.', fmt(air.Q, 2), fmt(st.ser.Qd, 2), fmt(air.xPenuh, 0), fmt(air.pmin, 2)) : TF('Debit floodway {0} m³/s masih di bawah kapasitas pipa {1} m³/s: pipa mengalir tidak penuh (udara masuk lewat mulut pipa, tidak ada tekanan negatif).', fmt(air.Q, 2), fmt(st.ser.Qd, 2)); }
      else if (st.ser.hglR) { kelas = air.pmin >= 0 ? 'aman' : 'bahaya'; isi = TF('Pipa penuh bertekanan. Tekanan terkecil di atas puncak pipa {0} m (Excel desain akhir lembar 01 langkah 1G: harus positif, tidak ada tekanan negatif).', fmt(air.pmin, 2)); }
      else { kelas = air.pmin >= 2 ? 'aman' : 'awas'; isi = TF('Pipa penuh bertekanan. Tekanan terkecil di atas puncak pipa {0} m (syarat paling sedikit 2 m).', fmt(air.pmin, 2)); }
      isi += '<span class="kecil">' + T('Status ini untuk saat yang sedang ditampilkan di animasi.') + ' ' + (st.main ? '' : T('Tekan Putar banjir untuk melihat seluruh kejadian.')) + '</span>';
    } else if (tepiZ !== null && b.jenis === 'kolam' && st.tgUtama) {
      // kolam: mercu ruas pelimpah darurat (h_p) boleh dilewati pada Q100 asal tanggul utama tidak terlimpas (Excel 08 Tabel K2)
      const jag = tepiZ - air.tingkat, jagU = tepiZ + st.tgUtama - air.tingkat;
      if (jagU < -1e-6) { kelas = 'bahaya'; isi = TF('MELIMPAS TANGGUL UTAMA: muka air {0} m di atas puncak tanggul utama.', fmt(-jagU, 2)); }
      else if (jag < -1e-6) { kelas = 'awas'; isi = TF('Ruas pelimpah darurat bekerja: air {0} m di atas mercunya. Tanggul utama aman, sisa tinggi {1} m.', fmt(-jag, 2), fmt(jagU, 2)); }
      else if (jag < 0.5) { kelas = 'awas'; isi = TF('Muka air {0} m di bawah mercu ruas pelimpah darurat; tanggul utama {1} m lebih tinggi lagi.', fmt(jag, 2), fmt(st.tgUtama, 2)); }
      else isi = TF('Aman: muka air masih {0} m di bawah mercu ruas pelimpah darurat ({1} m di bawah tanggul utama).', fmt(jag, 2), fmt(jagU, 2));
      isi += '<span class="kecil">' + T('Status ini untuk saat yang sedang ditampilkan di animasi.') + ' ' + (st.main ? '' : T('Tekan Putar banjir untuk melihat seluruh kejadian.')) + '</span>';
    } else if (tepiZ !== null) {
      const jag = tepiZ - air.tingkat;
      if (meluap) { kelas = 'bahaya'; isi = TF('MELUAP: muka air {0} m di atas {1}.', fmt(-jag, 2), T(JENIS[tipe(b)].pendek)); }
      else if (jag < 0.5) { kelas = 'awas'; isi = TF('Hampir meluap: sisa tinggi (jagaan) hanya {0} m.', fmt(jag, 2)); }
      else isi = TF('Aman: muka air masih {0} m di bawah {1}.', fmt(jag, 2), T(JENIS[tipe(b)].pendek));
      isi += '<span class="kecil">' + T('Status ini untuk saat yang sedang ditampilkan di animasi.') + ' ' + (st.main ? '' : T('Tekan Putar banjir untuk melihat seluruh kejadian.')) + '</span>';
    }
    if (el._isi !== isi) { el.className = 'status ' + kelas; el.innerHTML = isi; el._isi = isi; }
  }

  // ---------- grafik waktu ----------
  function gambarGrafik() {
    const W = graf.clientWidth, H = graf.clientHeight; gctx.clearRect(0, 0, W, H);
    const b = st.b; const S = st.ser; const pad = { l: 46, r: 12, t: 26, b: 22 }; // legenda di pita atas, di luar area plot
    let seri = [], nama = [], warna = [], sat = 'm³/s';
    if (b.jenis === 'kolam' && S.Qs) { seri = S.halus ? [S.halus.I, S.halus.O] : [S.I, S.O]; nama = ['masuk lewat pelimpah samping', S.revisi ? 'keluar lewat mercu tetap' : 'keluar lewat pipa']; warna = ['#0372c2', '#e65100']; }
    else if (b.jenis === 'bendungan' || (b.jenis === 'kolam' && S.H)) { seri = [S.I, S.O]; nama = ['air masuk', 'air keluar']; warna = ['#0372c2', '#e65100']; }
    else if (b.jenis === 'kolam') { const v = []; for (let i = 0; i < 145; i++) { const f = Math.min(1, i / 40); v.push(S.hStat * (f < 1 ? f : (i > 110 ? Math.max(0, 1 - (i - 110) / 35) : 1))); } seri = [v]; nama = ['muka air kolam']; warna = ['#0372c2']; sat = 'm'; }
    else if (b.jenis === 'floodway') { seri = [S.Q]; nama = ['debit floodway']; warna = ['#0372c2']; }
    else { seri = [S.Q]; nama = ['debit sungai']; warna = ['#0372c2']; }
    let mx = Math.max(...seri.flat(), 0.01), mn = Math.min(0, ...seri.flat()); if (mx - mn < 0.5) mx = mn + 1; mx += 0.06 * (mx - mn); // deret nol (mis. Kolam 2 Q2): sumbu 0 sampai 1
    const X = (i) => pad.l + i / 144 * (W - pad.l - pad.r); const Y = (v) => H - pad.b - (v - mn) / (mx - mn) * (H - pad.t - pad.b);
    gctx.font = '11px Segoe UI, Arial'; gctx.fillStyle = '#4a5663'; gctx.textAlign = 'right';
    const lk = niceStep((mx - mn) / 3);
    for (let v0 = Math.ceil(mn / lk) * lk; v0 <= mx; v0 += lk) { const v = Math.abs(v0) < lk * 1e-6 ? 0 : v0; gctx.fillText(fmt(v, lk < 1 ? 1 : 0), pad.l - 5, Y(v) + 4); gctx.strokeStyle = '#eef1f4'; gctx.beginPath(); gctx.moveTo(pad.l, Y(v)); gctx.lineTo(W - pad.r, Y(v)); gctx.stroke(); }
    for (let h = 0; h <= 24; h += 4) { gctx.textAlign = h === 24 ? 'right' : 'center'; gctx.fillText(h + (LANG === 'en' ? ' h' : ' jam'), h === 24 ? W - 2 : X(h * 6), H - 6); }
    seri.forEach((s, k) => { const kx = 144 / (s.length - 1); gctx.beginPath(); s.forEach((v, i) => (i ? gctx.lineTo(X(i * kx), Y(v)) : gctx.moveTo(X(i * kx), Y(v)))); gctx.strokeStyle = warna[k]; gctx.lineWidth = 2; gctx.stroke(); });
    if (b.jenis === 'bendungan') { // saat muka waduk melewati mercu pelimpah: air keluar melonjak karena pelimpah mulai bekerja
      const ms = num(st.geo.ekstra['mercu pelimpah']); const i0 = isFinite(ms) ? S.H.findIndex((h) => h >= ms) : -1;
      if (i0 > 0) { gctx.save(); gctx.setLineDash([4, 3]); gctx.strokeStyle = '#6a1b9a'; gctx.lineWidth = 1.2; gctx.beginPath(); gctx.moveTo(X(i0), pad.t + 10); gctx.lineTo(X(i0), H - pad.b); gctx.stroke(); gctx.restore();
        gctx.textAlign = 'right'; { const tx = T('pelimpah mulai bekerja'), lw = gctx.measureText(tx).width; gctx.fillStyle = 'rgba(255,255,255,0.88)'; gctx.fillRect(X(i0) - 6 - lw, pad.t + 12, lw + 4, 14); gctx.fillStyle = '#6a1b9a'; gctx.fillText(tx, X(i0) - 4, pad.t + 22); } }
    }
    gctx.textAlign = 'left'; { let xl = pad.l + 8; nama.forEach((n, k) => { const tx = T(n) + ' (' + sat + ')'; gctx.fillStyle = warna[k]; gctx.fillRect(xl, 9, 14, 3); gctx.fillText(tx, xl + 18, 14); xl += 18 + gctx.measureText(tx).width + 16; }); }
    gctx.strokeStyle = '#c62828'; gctx.lineWidth = 1.5; gctx.beginPath(); gctx.moveTo(X(st.t), pad.t); gctx.lineTo(X(st.t), H - pad.b); gctx.stroke();
    const jam = st.t / 6; $('waktu').textContent = TF('Waktu sejak hujan mulai: {0} jam {1} menit', Math.floor(jam), String(Math.round((jam % 1) * 60)).padStart(2, '0'));
  }

  // ---------- panel ----------
  function waktuPuncak() {
    const S = st.ser; const j = st.b.jenis;
    if (j === 'kolam' && S.halus) return S.halus.H.indexOf(Math.max(...S.halus.H)) / S.halus.f;
    if (j === 'bendungan' || (j === 'kolam' && S.H)) return S.H.indexOf(Math.max(...S.H));
    if (j === 'kolam') return 60;
    if (j === 'floodway') return S.tPk || 0;
    return S.Q.indexOf(Math.max(...S.Q));
  }
  // ---------- Cara analisis: blok buka tutup per bagian (tertutup bawaan). Isinya dibaca dari Excel: kalimat metode
  // di baris 2 lembar, judul LANGKAH + Tujuan, kolom Rumus dan kolom Sumber atau acuan pada langkah yang dibahas ----------
  const CARA_RUMUS_MAKS = 6;
  function caraBlok(S, re, tolak) {
    const g = window.WB[S]; if (!g) return [];
    const out = []; let cur = null, iR = -1, iS = -1;
    for (let r = 0; r < g.length; r++) {
      const row = g[r] || [], a = String(row[0] == null ? '' : row[0]);
      if (/^LANGKAH \d+[A-Z]?\b/.test(a) || (/^2[56]_BENDUNGAN/.test(S) && /^[A-L]\. \S/.test(a))) {
        cur = null; iR = iS = -1;
        if (/biaya|harga/i.test(a) || (re && !re.test(a)) || (tolak && tolak.test(a))) continue;
        cur = { a, ru: [], su: [] }; out.push(cur); continue;
      }
      if (!cur) continue;
      if (a === 'Uraian') { iR = row.findIndex((x) => x === 'Rumus'); iS = row.findIndex((x) => typeof x === 'string' && /^Sumber/.test(x)); continue; }
      if (iR < 0 || !a) continue;
      const ru = row[iR], su = iS >= 0 ? row[iS] : null;
      if (typeof ru === 'string' && ru && ru[0] !== '=' && /=/.test(ru) && cur.ru.length < CARA_RUMUS_MAKS && !cur.ru.some((x) => x[1] === ru)) cur.ru.push([a, ru]);
      if (typeof su === 'string' && su && su[0] !== '=' && !cur.su.includes(su) && cur.su.length < 4) cur.su.push(su);
    }
    return out;
  }
  function caraJudul(a) { // terjemahan utuh lebih dulu, lalu per bagian
    const t = T(a); const [jd, tj] = t.split(/▸ (?:Tujuan|Purpose):/);
    return { jd: (t === a ? T(jd.trim()) : jd.trim()).replace(/\s+$/, ''), tj: tj ? (t === a ? Tk(tj.trim()) : tj.trim()) : '' };
  }
  function caraHtml(o) {
    let h = '';
    if (o.ringkas) h += '<p>' + rumus(Tk(o.ringkas)) + '</p>';
    if (o.inti && o.inti.length) h += '<ol>' + o.inti.map(([j, f]) => '<li>' + rumus(T(j)) + (f ? '<div class="rumus">' + rumus(T(f)) + '</div>' : '') + '</li>').join('') + '</ol>';
    for (const [S, re, tolak, tanpaMetode] of o.lembar || []) {
      const g = window.WB[S]; if (!g) continue;
      const m = tanpaMetode ? '' : String((g[1] || [])[0] || ''), bl = caraBlok(S, re, tolak);
      if (!bl.length && !m) continue;
      h += '<div class="cara-lembar"><div class="cara-sumber">' + esc(T('Excel lembar')) + ' ' + esc(S) + '</div>' + (m ? '<p>' + rumus(Tk(m)) + '</p>' : '');
      if (bl.length) h += '<ol>' + bl.map((x) => { const j = caraJudul(x.a); return '<li><b>' + rumus(j.jd) + '</b>' + (j.tj ? '<div class="cara-tj">' + rumus(j.tj) + '</div>' : '') +
        (x.ru.length ? '<ul>' + x.ru.map(([u, f]) => '<li>' + rumus(T(u)) + ': <span class="rumus">' + rumus(T(f)) + '</span></li>').join('') + '</ul>' : '') +
        (x.su.length ? '<div class="cara-acuan">' + esc(T('Acuan')) + ': ' + x.su.map((s) => rumus(T(s))).join('; ') + '</div>' : '') + '</li>'; }).join('') + '</ol>';
      h += '</div>';
    }
    return h;
  }
  function pasangCara(wadahId, o, setelah) {
    if (o && o.lembar) o = Object.assign({}, o, { lembar: o.lembar.map((x) => (x[0] === '25_BENDUNGAN_50M' ? [S25].concat(x.slice(1)) : x)) });
    const box = $(wadahId); if (!box) return;
    let d = box.querySelector(':scope > details.cara'); const isi = o && !box.hidden ? caraHtml(o) : '';
    if (!isi) { if (d) d.hidden = true; return; }
    if (!d) {
      d = document.createElement('details'); d.className = 'cara'; d.innerHTML = '<summary></summary><div class="cara-isi"></div>';
      const ref = setelah ? box.querySelector(setelah) : box.querySelector(':scope > .sub'); if (ref) ref.after(d); else box.prepend(d);
    }
    d.hidden = false; d.querySelector('summary').textContent = T('Cara analisis'); d.querySelector('.cara-isi').innerHTML = isi;
  }
  const CARA_HIDRO = [['01_DATA', /Debit puncak rencana|Hidrograf 10 menit/], ['06_REDUKSI_BANGUNAN', /6H/, null, true]];
  const CARA_UTAMA = {
    bendung: [['02_BENDUNG', /Data lokasi|Hidraulika mercu|memperlambat|Peredam energi|luapan|intake|Muka air per kala/i, /Opsi Bd/]],
    sabo: [['03_SABO', /Data lokasi|Jenis aliran|Pelimpah sabo|Dimensi tubuh|Lantai|Muka air per kala/i]],
    checkdam: [['04_CHECKDAM', /Data desain|Lantai|Cek 57|Muka air per kala/i]],
    bendungan: [['05_BENDUNGAN_LATUPPA', /Data dan dimensi|penelusuran|jagaan|mercu WES/i], ['03_BENDUNGAN', /LANGKAH 3[ABCDH]\./]],
    bendunganUrugan: [['25_BENDUNGAN_50M', /^[ABCDFG]\./], ['03_BENDUNGAN', /LANGKAH 3[ABCDHI]\./]],
    bendungGerak: [['07_BENDUNG_GERAK', /Data|Kapasitas|Operasi|Kolam olak|Loncatan|Muka air per kala/i]],
    kolam: [['08_KOLAM', /Data|penelusuran|Pelimpah samping|Jagaan/i], ['18_DETAIL_KOLAM', /Muka air|Peredam|Bagian masuk/i], ['06_REDUKSI_BANGUNAN', /6G/, null, true]],
    kolamBd: [['02_BENDUNG', /Opsi Bd: kolam/, null, true]],
    floodway: [['01_FLOODWAY_BARU', /LANGKAH 1[ABCDEG]\./], ['02_KOLAM_INLET', /LANGKAH 2[ABC]\./]],
    tanggul: [['10_TANGGUL', /Penampang|Kapasitas|Muka air desain|semua bangunan/i]]
  };
  const CARA_STAB = {
    bendung: [['02_BENDUNG', /Rembesan \(Lane\)|Bligh/i, null, true], ['15_SF_KERING', /Tubuh gravitasi/]],
    sabo: [['03_SABO', /Stabilitas/i, null, true], ['15_SF_KERING', /Tubuh gravitasi/]],
    checkdam: [['04_CHECKDAM', /Stabilitas/i, null, true], ['15_SF_KERING', /Tubuh gravitasi/]],
    bendungan: [['05_BENDUNGAN_LATUPPA', /Stabilitas|Rembesan fondasi/i, null, true], ['15_SF_KERING', /Tubuh gravitasi/]],
    bendunganUrugan: [['25_BENDUNGAN_50M', /^[HK]\./, null, true], ['03_BENDUNGAN', /LANGKAH 3J\./, null, true]],
    bendungGerak: [['07_BENDUNG_GERAK', /Rembesan|Stabilitas/i, null, true], ['15_SF_KERING', /bendung gerak/i]],
    kolam: [['18_DETAIL_KOLAM', /Rembesan|Stabilitas/i, null, true], ['15_SF_KERING', /Tubuh gravitasi/]],
    floodway: [['09_FLOODWAY', /Struktur pipa|Faktor keamanan/i, null, true], ['02_KOLAM_INLET', /LANGKAH 2D\./, null, true]],
    tanggul: [['10_TANGGUL', /rembesan dan lereng/i, null, true]]
  };
  const CARA_RED_DAS = { Latuppa: /LANGKAH 6[ABDF]\./, Battang: /LANGKAH 6[ACDF]\./, Boting: /LANGKAH 6[AEF]\./ };
  function isiCara() {
    const b = st.b, tp = tipe(b);
    { const w = $('kotakCaraUtama'); w.hidden = false;
      pasangCara('kotakCaraUtama', { ringkas: 'Urutan hitungan untuk gambar, animasi dan grafik di atas: debit banjir tiap kala ulang lebih dulu, lalu hidraulika bangunan pada debit itu.', lembar: CARA_HIDRO.concat(CARA_UTAMA[tp] || []) }); }
    pasangCara('kotakReduksi', b.kolamBd ? { inti: [['Penelusuran banjir lewat tampungan (Modified Puls)', '(I₁ + I₂)/2 − (O₁ + O₂)/2 = (S₂ − S₁)/Δt'], ['Reduksi di lokasi', 'ΔQ = Q masuk − Q keluar; reduksi = ΔQ/Q masuk']], lembar: [['02_BENDUNG', /Opsi Bd: kolam/, null, true]] }
      : { inti: [['Penelusuran banjir lewat tampungan (Modified Puls)', '(I₁ + I₂)/2 − (O₁ + O₂)/2 = (S₂ − S₁)/Δt'], ['Reduksi di lokasi', 'ΔQ = Q masuk − Q keluar; reduksi = ΔQ/Q masuk'], ['Dampak di titik kontrol hilir', 'ΔQ marginal = Q paket penuh tanpa bangunan ini − Q paket penuh']], lembar: [['06_REDUKSI_BANGUNAN', CARA_RED_DAS[b.das] || null]] });
    pasangCara('kotakSedimen', { inti: [['Aliran tahunan', 'I = q̄·A·(detik per tahun)'], ['Efisiensi tangkap Brune (persamaan Dendy 1974)', 'TE = 0,97^(0,19^log₁₀(C/I)); TE* = maks(TE; F_B)'], ['Endapan tahun pertama', 'V_d = f_s·SSY·A·TE*/γ_d'],
      ['Batas bawah bila seluruh sedimen tertahan', 'T = C·γ_d/(f_s·SSY·A)'], ['Isian tahunan dihitung di DATA_SEDIMEN_TAHUNAN sampai endapan ≥ 99,9% C; tinggi endapan di as', 'h = H·(V/C)^(1/m)']], lembar: [['09_SEDIMEN_PENUH', /9A/]] });
    pasangCara('kotakRuntuh', { lembar: [['P06_KERUNTUHAN', null]] });
    pasangCara('kotakCfd', { ringkas: String((window.WB['20_CFD_KONTROL'] || [[], ['']])[1][0] || ''), inti: [
      ['Kondisi batas dari hidraulika 1D bangunan (tabel B lembar 20_CFD_KONTROL): debit kala ulang terpilih, muka air hulu dan hilir, tinggi air di atas mercu.', ''],
      ['Fungsi arus ψ (dinormalkan dengan debit satuan q) diselesaikan SOR merah hitam, ω = 1,2', '∇²ψ = −ζ/q; u = ∂ψ/∂z, w = −∂ψ/∂x'],
      ['Vortisitas ζ diangkut aliran (upwind) dan didifusikan viskositas turbulen ν_t; vortisitas dinding cara Thom', '∂ζ/∂t + u·∂ζ/∂x + w·∂ζ/∂z = ν_t·∇²ζ'],
      ['Langkah waktu otomatis menjaga kestabilan', 'Δt = 0,8/(|u|/Δx + (|w| + w_s)/Δz + 2ν_t·(1/Δx² + 1/Δz²))'],
      ['Sedimen: adveksi difusi konsentrasi C dengan kecepatan endap Rubey (1933); endapan bertambah di genangan hulu bila kecepatan dekat dasar kecil', '∂C/∂t + u·∂C/∂x + (w − w_s)·∂C/∂z = ν_t·∇²C'],
      ['Grid 80 × 30 sel (tampak samping) dan 64 × 32 sel (tampak atas). Hasil menunjukkan pola arus, pusaran dan zona endap.', '']] });
    pasangCara('kotakFem', { lembar: [['23_FEM_AIR_BATU', null]] });
    pasangCara('kotakStab', { lembar: CARA_STAB[tp] || [] });
    pasangCara('kotakBishop', { lembar: tp === 'bendunganUrugan' ? [['25_BENDUNGAN_50M', /^[IJ]\./, null, true]] : [['13_BISHOP', null]] });
    pasangCara('kotakSumur', { lembar: [['04_CHECKDAM', /Sumur resapan/i, null, true]] });
    pasangCara('kotakTambahan', { lembar: [['17_ANALISIS_TAMBAHAN', null]] }, ':scope > p');
    pasangCara('kotakKolam', { lembar: [['18_DETAIL_KOLAM', null]] }, ':scope > p');
    pasangCara('kotakDrain', { lembar: [['19_DRAINASE_TIRAI', null]] }, ':scope > p');
    pasangCara('kotakCekSemua', { lembar: [['14_RINGKASAN_CEK', null]] });
    pasangCara('kotakUkuran', { ringkas: 'Ukuran di sini sama dengan isian kuning di DASHBOARD Excel. Setiap perubahan ukuran menghitung ulang seluruh rumus Excel langsung di browser dengan mesin rumus yang membaca rumus asli tiap sel, sehingga gambar, muka air, status dan semua tabel ikut berubah. Tombol Kembali ke desain mengembalikan ukuran resmi.' });
    for (const c of LAIN) pasangCara(c.id, { lembar: [[c.S, c.langkah ? /Opsi Bd: kolam/ : c.cari || null, null, !!(c.langkah || c.cari)]] });
  }
  function bukaBangunan(b) {
    if (b.jenis === 'mangrove') return bukaMangrove(b);
    $('panel').classList.remove('mode-mg'); st.b = b; idAktif = b.id; S25 = b.lembar25 || '25_BENDUNGAN_50M'; siapkan(b);
    $('pJenis').textContent = T(b.judul || JENIS[tipe(b)].judul) + ' · ' + T('DAS') + ' ' + b.das;
    $('pNama').textContent = T(b.nama);
    $('pApa').textContent = T(b.apa || JENIS[tipe(b)].apa);
    $('pGambar').textContent = T(JENIS[tipe(b)].gambar);
    $('ketGrafik').textContent = b.jenis === 'bendungan' ? T('Garis air keluar patah saat muka waduk melewati mercu pelimpah: sebelum itu air hanya keluar lewat lubang dasar, sesudahnya pelimpah ikut mengalirkan air (garis ungu putus putus).') : '';
    document.querySelectorAll('#daftar li').forEach((li) => li.classList.toggle('aktif', li.dataset.id === (b.induk || b.id)));
    // lubang dasar bendungan
    st.lubang = null;
    if (b.jenis === 'bendungan' && !b.seriKol) { const lr = b.seriR ? lubangRevisi(b) : null; if (lr && isFinite(lr.hn) && isFinite(lr.b)) st.lubang = lubangDari(lr.hn, lr.hn + lr.b); else { const s = KARTU[tipe(b)].lembar; const hn = num(book.A(s, b.kol + '9')), bb = num(book.A(s, b.kol + '10')); st.lubang = lubangDari(hn, hn + bb); } }
    st.fwUkurX = NaN; isiFwUkur();
    isiKala(); isiKondisi(); isiBagianKolam(); isiBagianDam(); isiBagianBd(); isiTepi(); isiUkuran(); isiAngka(); isiCek(); isiTambahan(); isiKolam(); isiDrainase(); isiLain(); isiFem(); isiSumur(); isiFwL(); isiJaring(); isiStab(); isiBishop(); isiLompat(); legenda(); isiCara();
    st.t = waktuPuncak(); hitungAtas(); aturUkuran(); hitungView(); gambar(0);
    sorotPeta(b); aturUkuranCfd(); cfdSiapkan();
  }
  function hitungAtas() { // muka air tertinggi untuk skala gambar
    let mx = -99; const dt = st.b.jenis === 'kolam' ? 0.25 : 2; // kolam: langkah halus agar muka tertinggi sama dengan Excel
    for (let t = 0; t < 145; t += dt) { const a = hitungAir(st.b, t); mx = Math.max(mx, a.tingkat || -99); }
    if (st.b.jenis === 'kolam') mx = Math.max(mx, hitungAir(st.b, waktuPuncak()).tingkat || -99); // tepat di puncak deret Excel
    st.zAtasMaks = mx;
  }
  function segar() { // dipanggil setelah ukuran berubah
    if (st.b && st.b.jenis === 'mangrove') { isiMg(); isiLain(); daftarStatus(); gambar(0); return; }
    const t = st.t; siapkan(st.b); st.t = t;
    if (st.b.jenis === 'bendungan' && !st.b.seriKol) { const lr = st.b.seriR ? lubangRevisi(st.b) : null; if (lr && isFinite(lr.hn) && isFinite(lr.b)) st.lubang = lubangDari(lr.hn, lr.hn + lr.b); else { const s = KARTU[tipe(st.b)].lembar; const hn = num(book.A(s, st.b.kol + '9')), bb = num(book.A(s, st.b.kol + '10')); st.lubang = lubangDari(hn, hn + bb); } }
    isiTepi(); isiAngka(); isiCek(); isiTambahan(); isiKolam(); isiDrainase(); isiLain(); isiFem(); isiSumur(); isiFwL(); isiJaring(); isiStab(); isiBishop(); isiLompat(); hitungAtas(); hitungView(); isiUkuranNilai(); gambar(0); daftarStatus(); cfdSiapkan();
  }
  function legenda() {
    const J = JENIS[tipe(st.b)]; const set = new Set(J.lapisan.map((l) => l[0]));
    $('legenda').innerHTML = [...set].map((g) => '<span><i style="background:' + (g === 'air' ? WARNA.air : WARNA[g]) + '"></i>' + T(NAMA_LAPIS[g]) + '</span>').join('') + '<span><i style="background:#fff;border-radius:50%"></i>' + T('arah dan kecepatan aliran') + '</span>'
    if (st.geo && st.geo.L.h) $('legenda').innerHTML += '<span><i style="background:#0b4f8a"></i>' + T('lubang drainase / suling suling (lembar 19)') + '</span>';
    { const d = st.b.seriKol ? null : dataLindungan(st.b); if (d) $('legenda').innerHTML += '<span><i style="background:' + (d.blok ? '#c2c6cb' : '#a39a8b') + '"></i>' + T('lindungan hilir') + ': ' + (d.jenis ? esc(T(d.jenis)) + ', ' : '') + 'L<sub>r</sub> ' + fmt(d.Lr, 1) + ' m</span>'; }
  }
  // ---------- dinding mangrove muara (Excel desain akhir lembar 04, satu kolom per muara): tampak atas dan potongan melintang ----------
  const S04 = '04_DINDING_MANGROVE';
  function mgData(b) {
    const g = window.WB[S04]; if (!g || !b || !b.kolMg) return null; const iH = g.findIndex((r) => r && r[0] === 'Uraian'); if (iH < 0) return null;
    const c = g[iH].indexOf(b.kolMg); if (c < 0) return null;
    const sim = {}; g.forEach((r, i) => { const k = r && r[1] != null ? String(r[1]).trim() : ''; if (k && !(k in sim)) sim[k] = i; });
    const v = (k) => (k in sim ? num(book.get(S04, sim[k], c)) : NaN), lab = (k) => (k in sim ? String(g[sim[k]][0]) : k);
    const cek = []; g.forEach((r, i) => { const a = r && typeof r[0] === 'string' ? r[0] : ''; if (/^Cek /.test(a)) { const x0 = book.get(S04, i, c), x = x0 == null ? '' : String(x0); cek.push({ teks: a, nilai: x, ok: /^OK$|aman|terbilas/i.test(x) && !/tidak|gagal|perlu/i.test(x) }); } });
    const dampak = g.map((r) => (r && typeof r[0] === 'string' ? r[0] : '')).find((a) => /^Dampak dinding pada banjir/.test(a)) || '';
    const D = { c, sim, lab, cek, dampak };
    for (const [k, s] of [['Q', 'Q'], ['Q2', 'Q₂'], ['zb', 'z_b'], ['z1', 'z_1'], ['llwl', 'LLWL'], ['zberm', 'z_berm'], ['Ba', 'B_a'], ['m', 'm'], ['W', 'W'], ['Bd', 'B_d'], ['Bs', 'B_s'], ['Lx', 'L_x'], ['kj', 'k_j'], ['vi0', 'v_i0'], ['vi1', 'v_i1'], ['Ld', 'L_d'], ['bb', 'b_b'], ['A', 'A'], ['v', 'v'], ['W0', 'W₀'], ['v0', 'v₀'], ['dz', 'Δz'], ['zp', 'z_p'], ['zizin', 'z_izin'], ['ys', 'y_s'], ['yc', 'y_c'], ['vs', 'v_s'], ['Ucr', 'U_cr'], ['Ad', 'A_d'], ['N', 'N'], ['zt', 'z_t'], ['Wc', 'W_c'], ['sb', 's*'], ['Ax', 'A_x']]) D[k] = v(s);
    if (!(D.Ld > 0)) D.Ld = (D.Bs || 270) + (D.Lx || 0);
    return D;
  }
  function statusMangrove(b) { const D = mgData(b); if (!D) return 'SEMUA 0 CEK AMAN'; const n = D.cek.length, m = D.cek.filter((x) => !x.ok).length; return m ? m + ' DARI ' + n + ' CEK PERLU TINDAKAN' : 'SEMUA ' + n + ' CEK AMAN'; }
  function kegunaan10C(kode) { const g = window.WB['10_KALKULATOR'] || []; const iH = g.findIndex((r) => r && r[0] === 'DAS' && r[1] === 'Kode'); if (iH < 0) return ''; const cK = g[iH].indexOf('Kegunaan'); for (let r = iH + 1; r < g.length && g[r] && g[r][0]; r++) if (g[r][1] === kode) return String(g[r][cK] || ''); return ''; }
  function bukaMangrove(b) {
    berhenti(); book.reset(); st.b = b; idAktif = b.id; S25 = b.lembar25 || '25_BENDUNGAN_50M'; st.mgPart = []; st.mgT = undefined; st.bagMg = st.bagMg || 'ta';
    $('panel').classList.add('mode-mg');
    $('pJenis').textContent = T(JENIS.mangrove.judul) + ' · ' + T('DAS') + ' ' + b.das;
    $('pNama').textContent = T(b.nama); $('pApa').textContent = T(JENIS.mangrove.apa);
    document.querySelectorAll('#daftar li').forEach((li) => li.classList.toggle('aktif', li.dataset.id === b.id));
    isiBagianMg(); isiMg(); sv.sungai = b.das; isiLain();
    sorotPeta(b); gambar(0);
  }
  function isiBagianMg() {
    const box = $('pilihBagianMg'); box.innerHTML = '';
    [['ta', 'Tampak atas', 'arus sungai keluar di antara dua dinding lalu menyebar di laut'], ['pm', 'Potongan melintang', 'alur rendah, lantai di antara dinding dan muka air saat banjir']].forEach(([k, t, ket]) => {
      const bt = document.createElement('button'); bt.innerHTML = '<b>' + T(t) + '</b><span class="kecil">' + T(ket) + '</span>'; if (k === st.bagMg) bt.classList.add('aktif');
      bt.onclick = () => { st.bagMg = k; isiBagianMg(); $('pGambar').textContent = T(k === 'ta' ? JENIS.mangrove.gambar : 'Potongan melintang saluran keluar di antara dua dinding mangrove (dilihat dari laut). Skala tegak dibesarkan. Ukuran dari Excel desain akhir lembar 04.'); gambar(0); };
      box.appendChild(bt);
    });
  }
  function isiMg() {
    const b = st.b, D = mgData(b); st.mg = D; const box = $('kotakMg'); if (!D) { box.innerHTML = ''; return; }
    const n = D.cek.length, gagal = D.cek.filter((x) => !x.ok).length, el = $('status'); el._isi = null;
    el.className = 'status ' + (gagal ? 'awas' : 'aman');
    el.innerHTML = (gagal ? TF('{0} dari {1} cek dinding mangrove perlu tindakan.', gagal, n) : TF('Aman: semua {0} cek dinding mangrove terpenuhi. Muka air di garis pantai {1} m, batas {2} m.', n, fmt(D.zp, 2), fmt(D.zizin, 2))) +
      '<span class="kecil">' + T('Dinding mangrove tidak mengurangi debit banjir. Kegunaannya menjaga muara tetap terbuka dan mengarahkan arus ke laut.') + '</span>';
    $('legenda').innerHTML = [['#2f7fd0', 'air sungai dan laut'], ['#2e7d32', 'dinding mangrove (pagar bambu ganda, isi pasir)'], ['#9ccc65', 'sabuk mangrove pantai'], ['#e9dcb4', 'daratan']].map(([w, t]) => '<span><i style="background:' + w + '"></i>' + T(t) + '</span>').join('') + '<span><i style="background:#fff;border-radius:50%"></i>' + T('arah dan kecepatan aliran') + '</span>';
    $('pGambar').textContent = T(st.bagMg === 'pm' ? 'Potongan melintang saluran keluar di antara dua dinding mangrove (dilihat dari laut). Skala tegak dibesarkan. Ukuran dari Excel desain akhir lembar 04.' : JENIS.mangrove.gambar);
    $('kInfo').innerHTML = TF('Q25 di muara {0} m³/s · kecepatan di saluran {1} m/s · tanpa dinding arus melebar sampai {2} m dan melambat ke {3} m/s · muka air di garis pantai naik {4} m menjadi +{5} m (batas +{6} m)', fmt(D.Q, 0), fmt(D.v, 2), fmt(D.W0, 0), fmt(D.v0, 2), fmt(D.dz, 2), fmt(D.zp, 2), fmt(D.zizin, 2));
    const baris = [['Q', 'm³/s'], ['W', 'm'], ['B_d', 'm'], ['B_s', 'm'], ['L_x', 'm'], ['L_d', 'm'], ['B_a', 'm'], ['v', 'm/s'], ['W₀', 'm'], ['v₀', 'm/s'], ['Δz', 'm'], ['z_p', 'm'], ['z_izin', 'm'], ['v_s', 'm/s'], ['U_cr', 'm/s'], ['W_c', 'm'], ['s*', 'm'], ['A_x', 'm²'], ['A_d', 'm²'], ['N', 'batang']];
    let h = '<div class="sub">' + T('Hidraulika dan ukuran dinding mangrove') + ' <span class="kecil">' + TF('Excel desain akhir lembar 04, kolom {0}', b.kolMg) + '</span></div><table class="t17">';
    for (const [s, sat] of baris) { if (!(s in D.sim)) continue; const x = num(book.get(S04, D.sim[s], D.c)); h += '<tr><td>' + rumus(T(D.lab(s))) + ' <i>' + rumus(s) + '</i></td><td class="nilai">' + (isFinite(x) ? fmt(x, Math.abs(x) >= 1000 || Number.isInteger(x) ? 0 : 2) : '–') + '</td><td class="satuan">' + esc(T(sat)) + '</td></tr>'; }
    h += '</table><div class="sub">' + T('Pemeriksaan') + ' <span class="kecil">' + TF('{0} dari {1} cek aman', n - gagal, n) + '</span></div><ul class="cek">' + D.cek.map((x) => '<li class="' + (x.ok ? 'ok' : 'tidak') + '"><span class="t">' + rumus(T(x.teks)) + '</span><span class="s">' + esc(T(x.nilai)) + '</span></li>').join('') + '</ul>';
    const kg = kegunaan10C(b.id); if (kg || D.dampak) h += '<div class="sub">' + T('Kegunaan dan dampak pada banjir') + '</div>' + (kg ? '<p class="kecil">' + rumus(Tk(kg)) + '</p>' : '') + (D.dampak ? '<p class="kecil">' + rumus(Tk(D.dampak)) + '</p>' : '');
    box.innerHTML = h; pasangCara('kotakMg', { lembar: [[S04, /^LANGKAH 4[ABCD]\./]] });
  }
  function gambarMg(dt) {
    const D = st.mg, W = kan.clientWidth, H = kan.clientHeight; ctx.clearRect(0, 0, W, H); if (!D) return;
    const ukur = $('cekUkuran').checked, ukurMA = $('cekMukaAir').checked, F11 = '600 11.5px Segoe UI, Arial';
    const halo = (t, x, y, al, warna, f, gelap) => { ctx.font = f || '600 12px Segoe UI, Arial'; ctx.textAlign = al || 'left'; ctx.textBaseline = 'middle'; ctx.lineJoin = 'round'; ctx.lineWidth = 3.5; ctx.strokeStyle = gelap ? 'rgba(10,40,70,.85)' : 'rgba(255,255,255,.92)'; ctx.strokeText(t, x, y); ctx.fillStyle = warna || '#1d2733'; ctx.fillText(t, x, y); };
    const garisUkur = (x1, y1, x2, y2, t, warna, sisi, gelap) => { ctx.save(); ctx.strokeStyle = warna; ctx.fillStyle = warna; ctx.lineWidth = 1.2; ctx.beginPath(); ctx.moveTo(x1, y1); ctx.lineTo(x2, y2); ctx.stroke(); const a = Math.atan2(y2 - y1, x2 - x1); for (const [x, y, s] of [[x1, y1, 1], [x2, y2, -1]]) { ctx.beginPath(); ctx.moveTo(x, y); ctx.lineTo(x + s * 7 * Math.cos(a - 0.4), y + s * 7 * Math.sin(a - 0.4)); ctx.lineTo(x + s * 7 * Math.cos(a + 0.4), y + s * 7 * Math.sin(a + 0.4)); ctx.closePath(); ctx.fill(); } ctx.restore(); const vert = Math.abs(x2 - x1) < Math.abs(y2 - y1); halo(t, (x1 + x2) / 2 + (vert ? (sisi || 1) * 7 : 0), (y1 + y2) / 2 + (vert ? 0 : (sisi || -1) * 9), vert ? ((sisi || 1) > 0 ? 'left' : 'right') : 'center', warna, F11, gelap); };
    const tAnim = jamVis / 1000;
    if (st.bagMg === 'pm') { // ---------- potongan melintang ----------
      const hb = D.W / 2 + D.Bd + 12, zTop = Math.max(D.zp, D.z1) + 2.7, zBot = D.zb - 0.8, pad = { l: 46, r: 16, t: 22, b: 30 };
      const kx = (W - pad.l - pad.r) / (2 * hb), kz = (H - pad.t - pad.b) / (zTop - zBot), X = (y) => pad.l + (y + hb) * kx, Z = (z) => pad.t + (zTop - z) * kz;
      const langit = ctx.createLinearGradient(0, 0, 0, H); langit.addColorStop(0, '#dcecf9'); langit.addColorStop(1, '#f4f8fb'); ctx.fillStyle = langit; ctx.fillRect(0, 0, W, H);
      ctx.fillStyle = '#5b6773'; ctx.font = '11px Segoe UI, Arial'; ctx.textAlign = 'right'; ctx.textBaseline = 'middle'; for (let z = Math.ceil(zBot); z <= zTop; z++) { ctx.fillText((z > 0 ? '+' : '') + fmt(z, 0), pad.l - 6, Z(z)); ctx.strokeStyle = 'rgba(0,0,0,.06)'; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(pad.l, Z(z)); ctx.lineTo(W - pad.r, Z(z)); ctx.stroke(); }
      const yb = D.Ba / 2, yt = D.bb / 2, yw = D.W / 2, yo = D.W / 2 + D.Bd, zt = isFinite(D.zt) ? D.zt : 0.3, zA = D.zp + 0.04 * Math.sin(tAnim * 1.6);
      // air diam di antara pohon dinding (tidak dihitung mengalir), lalu air mengalir di saluran
      ctx.fillStyle = 'rgba(110,170,220,.35)'; ctx.fillRect(X(-hb), Z(zA), X(hb) - X(-hb), Z(zt) - Z(zA));
      ctx.beginPath(); ctx.moveTo(X(-yw), Z(zA)); for (let i = 0; i <= 40; i++) { const y = -yw + (2 * yw) * i / 40; ctx.lineTo(X(y), Z(zA + 0.03 * Math.sin(y / 6 + tAnim * 3))); } ctx.lineTo(X(yw), Z(D.zberm)); ctx.lineTo(X(yt), Z(D.zberm)); ctx.lineTo(X(yb), Z(D.zb)); ctx.lineTo(X(-yb), Z(D.zb)); ctx.lineTo(X(-yt), Z(D.zberm)); ctx.lineTo(X(-yw), Z(D.zberm)); ctx.closePath();
      const ga = ctx.createLinearGradient(0, Z(zA), 0, Z(D.zb)); ga.addColorStop(0, 'rgba(78,160,226,.9)'); ga.addColorStop(1, 'rgba(22,92,160,.95)'); ctx.fillStyle = ga; ctx.fill();
      const tanah = [[-hb, zt], [-yw, zt], [-yw, D.zberm], [-yt, D.zberm], [-yb, D.zb], [yb, D.zb], [yt, D.zberm], [yw, D.zberm], [yw, zt], [hb, zt]];
      ctx.beginPath(); tanah.forEach(([y, z], i) => (i ? ctx.lineTo(X(y), Z(z)) : ctx.moveTo(X(y), Z(z)))); ctx.lineTo(X(hb), Z(zBot)); ctx.lineTo(X(-hb), Z(zBot)); ctx.closePath(); ctx.fillStyle = '#d8c79a'; ctx.fill(); ctx.strokeStyle = '#8a7650'; ctx.lineWidth = 1.2; ctx.stroke();
      // dinding: isi pasir di dalam pagar bambu ganda, fasin hidup di muka alur, mangrove 1 × 1 m
      const hMaks = Math.min(58, 0.42 * (Z(zt) - pad.t));
      for (const s of [-1, 1]) {
        const a = s * yw, c = s * yo; ctx.fillStyle = '#e4d3a0'; ctx.fillRect(Math.min(X(a), X(c)), Z(zt), Math.abs(X(c) - X(a)), Z(D.zberm) - Z(zt));
        for (const [yy, arah] of [[a, -s], [c, s]]) for (let q = 0; q < 2; q++) { const x = X(yy) + arah * q * 4; ctx.strokeStyle = '#7b5e3c'; ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(x, Z(D.zberm - 0.5)); ctx.lineTo(x, Z(zt + 1.1)); ctx.stroke(); }
        ctx.strokeStyle = '#8bc34a'; ctx.lineWidth = 3; ctx.beginPath(); ctx.moveTo(X(a), Z(D.zberm)); ctx.lineTo(X(a), Z(zt)); ctx.stroke();
        const nPohon = Math.max(4, Math.round(Math.abs(X(c) - X(a)) / 16));
        for (let q = 0; q < nPohon; q++) { const y = a + (c - a) * (q + 0.5) / nPohon, x = X(y), z0 = Z(zt), hT = hMaks * (0.8 + 0.25 * acakT(q, s)), sw = 1.5 * Math.sin(tAnim * 0.9 + q);
          ctx.strokeStyle = '#6d4c41'; ctx.lineWidth = 1.2; for (const r of [-6, -3, 3, 6]) { ctx.beginPath(); ctx.moveTo(x, z0 - hT * 0.35); ctx.quadraticCurveTo(x + r * 0.6, z0 - hT * 0.25, x + r, z0); ctx.stroke(); }
          ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(x, z0 - hT * 0.3); ctx.lineTo(x + sw * 0.5, z0 - hT * 0.75); ctx.stroke();
          ctx.fillStyle = q % 2 ? '#2e7d32' : '#388e3c'; ctx.beginPath(); ctx.ellipse(x + sw, z0 - hT * 0.8, 10, hT * 0.24, 0, 0, Math.PI * 2); ctx.fill(); }
      }
      // aliran keluar ke laut, tegak lurus bidang gambar
      ctx.strokeStyle = 'rgba(255,255,255,.85)'; ctx.fillStyle = 'rgba(255,255,255,.9)'; ctx.lineWidth = 1.4;
      for (let q = 0; q < 20; q++) { const y = -yw * 0.9 + 1.8 * yw * acakT(q, 3), ay = Math.abs(y), zlo = ay < yb ? D.zb : ay < yt ? D.zb + (D.zberm - D.zb) * (ay - yb) / Math.max(0.1, yt - yb) : D.zberm, z = zlo + (zA - zlo) * (0.2 + 0.6 * acakT(q, 7)), r = 4 + 1.5 * Math.sin(tAnim * 4 + q);
        ctx.beginPath(); ctx.arc(X(y), Z(z), r, 0, Math.PI * 2); ctx.stroke(); ctx.beginPath(); ctx.arc(X(y), Z(z), 1.6, 0, Math.PI * 2); ctx.fill(); }
      halo(T('arus keluar ke laut (tegak lurus gambar)'), X(0), Z(D.zberm) - 12, 'center', '#ffffff', null, true);
      // garis muka air
      const mArah = [[D.zp, '#0b4f8a', TF('muka air di garis pantai zp +{0} m', fmt(D.zp, 2)), []], [D.z1, '#1565c0', TF('muka laut saat banjir z1 +{0} m', fmt(D.z1, 2)), [6, 4]], [D.llwl, '#5c6bc0', TF('surut terendah LLWL {0} m', fmt(D.llwl, 2)), [6, 4]]];
      for (const [z, w, , das] of mArah) { if (!isFinite(z)) continue; ctx.save(); ctx.setLineDash(das); ctx.strokeStyle = w; ctx.lineWidth = 1.4; ctx.beginPath(); ctx.moveTo(X(-hb), Z(z)); ctx.lineTo(X(hb), Z(z)); ctx.stroke(); ctx.restore(); }
      if (ukurMA) { const pakai = []; for (const [z, w, t] of mArah) { if (!isFinite(z)) continue; const luar = z === D.llwl; let ty = Z(z) + (z === D.zp ? -9 : 9); for (const q of pakai) if (Math.abs(q - ty) < 14) ty = q + (ty < q ? -14 : 14); if (!luar) pakai.push(ty); halo(t, luar ? X(hb) - 4 : X(yw) - 8, ty, 'right', w, F11); } }
      // nama dan ukuran di atas gambar
      halo(T('dinding mangrove kiri'), X(-(yw + yo) / 2), pad.t - 6, 'center', '#1b5e20'); halo(T('saluran keluar'), X(0), pad.t - 6, 'center', '#0b3c66'); halo(T('dinding mangrove kanan'), X((yw + yo) / 2), pad.t - 6, 'center', '#1b5e20');
      if (ukur) {
        const yU = pad.t + 18; garisUkur(X(-yw), yU, X(yw), yU, 'W = ' + fmt(D.W, 0) + ' m', '#c62828'); garisUkur(X(yw), yU, X(yo), yU, 'Bd = ' + fmt(D.Bd, 0) + ' m', '#c62828'); garisUkur(X(-yo), yU, X(-yw), yU, 'Bd = ' + fmt(D.Bd, 0) + ' m', '#c62828');
        garisUkur(X(-yb), Z(D.zb) + 22, X(yb), Z(D.zb) + 22, 'Ba = ' + fmt(D.Ba, 0) + ' m', '#c62828', 1);
        halo('zb ' + fmt(D.zb, 2) + ' m', X(yb) + 8, Z(D.zb) - 8, 'left', '#c62828', F11);
        halo(TF('lantai di antara dinding {0} m', fmt(D.zberm, 2)), X(yt) + 10, Z(D.zberm) + 12, 'left', '#c62828', F11);
        halo('1 : ' + fmt(D.m, 1), X((yb + yt) / 2) + 10, Z((D.zb + D.zberm) / 2), 'left', '#c62828', F11);
        halo(TF('lantai tanam +{0} m', fmt(zt, 2)), X(-(yw + yo) / 2), Z(D.zberm) + 14, 'center', '#c62828', F11);
      }
      return;
    }
    // ---------- tampak atas ----------
    const Ld = D.Ld, Bs = D.Bs, hw0 = D.W / 2, W0 = D.W0 || D.W, kj = isFinite(D.kj) ? D.kj : 0.25, sMin = -Math.max(70, 0.28 * Ld), sMax = Ld + Math.max(150, 0.55 * Ld);
    const Y = Math.max(hw0 + D.Bd + 45, W0 / 2 + 35, hw0 + kj * (sMax - Ld) + 15), pad = { l: 16, r: 16, t: 24, b: 28 };
    const k = Math.min((W - pad.l - pad.r) / (sMax - sMin), (H - pad.t - pad.b) / (2 * Y)), ox = pad.l + ((W - pad.l - pad.r) - k * (sMax - sMin)) / 2, oy = H / 2 + (pad.t - pad.b) / 2;
    const X = (s) => ox + (s - sMin) * k, Yp = (y) => oy + y * k, x0 = X(sMin), x1 = X(sMax);
    // daratan, sabuk mangrove, laut
    ctx.fillStyle = '#e9dcb4'; ctx.fillRect(0, 0, X(0), H);
    const gl = ctx.createLinearGradient(X(Bs), 0, W, 0); gl.addColorStop(0, '#5fa6dd'); gl.addColorStop(1, '#2f6fae'); ctx.fillStyle = gl; ctx.fillRect(X(Bs), 0, W - X(Bs), H);
    ctx.strokeStyle = 'rgba(255,255,255,.25)'; ctx.lineWidth = 1; for (let i = 0; i < 9; i++) { const yy = (i + 0.5) * H / 9; ctx.beginPath(); for (let x = X(Bs); x <= W; x += 6) { const z = yy + 3 * Math.sin(x / 22 + tAnim * 1.2 + i); x === X(Bs) ? ctx.moveTo(x, z) : ctx.lineTo(x, z); } ctx.stroke(); }
    ctx.fillStyle = '#9ccc65'; ctx.fillRect(X(0), 0, X(Bs) - X(0), H);
    ctx.fillStyle = 'rgba(56,142,60,.55)'; for (let i = 0; i < 520; i++) { const x = X(0) + (X(Bs) - X(0)) * acakT(i, 1), y = H * acakT(i, 2); if (Math.abs(y - oy) < (hw0 + D.Bd) * k + 2) continue; ctx.beginPath(); ctx.arc(x, y, 1.6 + 1.6 * acakT(i, 3), 0, Math.PI * 2); ctx.fill(); }
    // sungai di darat dan saluran keluar di antara dinding, alur rendah di tengah
    ctx.fillStyle = '#3d8fd6'; ctx.fillRect(x0, Yp(-hw0), X(Ld) - x0, Yp(hw0) - Yp(-hw0));
    ctx.fillStyle = 'rgba(16,74,140,.45)'; ctx.fillRect(x0, Yp(-D.bb / 2), X(Ld) - x0, Yp(D.bb / 2) - Yp(-D.bb / 2));
    ctx.strokeStyle = '#6b7b8c'; ctx.lineWidth = 2.2; for (const s of [-1, 1]) { ctx.beginPath(); ctx.moveTo(x0, Yp(s * hw0)); ctx.lineTo(X(0), Yp(s * hw0)); ctx.stroke(); }
    // air keluar di laut, melebar k_j tiap sisi
    ctx.beginPath(); ctx.moveTo(X(Ld), Yp(-hw0)); for (let s = Ld; s <= sMax; s += 5) ctx.lineTo(X(s), Yp(-(hw0 + kj * (s - Ld)))); for (let s = sMax; s >= Ld; s -= 5) ctx.lineTo(X(s), Yp(hw0 + kj * (s - Ld))); ctx.closePath();
    const gp = ctx.createLinearGradient(X(Ld), 0, x1, 0); gp.addColorStop(0, 'rgba(120,170,200,.75)'); gp.addColorStop(1, 'rgba(120,170,200,0)'); ctx.fillStyle = gp; ctx.fill();
    // dinding mangrove: isi pasir ditanami mangrove, pagar bambu ganda di muka alur dan muka luar, fasin hidup di muka alur
    // tepi luar dinding = yang lebih jauh dari 50 m dan tepi corong (W_c di tepi laut sabuk); baji mulai di s*
    const ec = isFinite(D.Wc) && D.Wc > D.W ? (D.Wc - D.W) / 2 : 0, sB = ec > D.Bd ? (isFinite(D.sb) ? D.sb : D.Bd / ec * Ld) : Ld, eL = Math.max(D.Bd, ec);
    st.mgBaji = { ec, sB, eL };
    for (const s of [-1, 1]) { const ya = s * hw0, yb2 = s * (hw0 + D.Bd), yc2 = s * (hw0 + eL), top = Math.min(Yp(ya), Yp(yc2)), hgt = Math.abs(Yp(yc2) - Yp(ya));
      const jalur = () => { ctx.beginPath(); ctx.moveTo(X(0), Yp(ya)); ctx.lineTo(X(Ld), Yp(ya)); ctx.lineTo(X(Ld), Yp(yc2)); if (sB < Ld) ctx.lineTo(X(sB), Yp(yb2)); ctx.lineTo(X(0), Yp(yb2)); ctx.closePath(); };
      ctx.save(); jalur(); ctx.fillStyle = '#2e7d32'; ctx.fill(); ctx.clip();
      ctx.fillStyle = 'rgba(17,64,22,.75)'; for (let i = 0; i < 280; i++) { const x = X(0) + (X(Ld) - X(0)) * acakT(i, s + 5), y = top + hgt * acakT(i, s + 9); ctx.beginPath(); ctx.arc(x, y, 1.3 + 1.2 * acakT(i, s + 11), 0, Math.PI * 2); ctx.fill(); }
      ctx.restore();
      ctx.strokeStyle = '#8d6e63'; ctx.lineWidth = 2; ctx.setLineDash([5, 3]); jalur(); ctx.stroke(); ctx.setLineDash([]);
      if (sB < Ld) { ctx.save(); ctx.strokeStyle = 'rgba(255,255,255,.55)'; ctx.lineWidth = 1; ctx.setLineDash([3, 3]); ctx.beginPath(); ctx.moveTo(X(sB), Yp(yb2)); ctx.lineTo(X(Ld), Yp(yb2)); ctx.stroke(); ctx.restore(); }
      ctx.strokeStyle = '#c0ca33'; ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(X(0), Yp(ya)); ctx.lineTo(X(Ld), Yp(ya)); ctx.stroke(); }
    // pembanding tanpa dinding: arus melebar dari garis pantai sampai W0 di tepi laut sabuk
    ctx.save(); ctx.setLineDash([7, 5]); ctx.strokeStyle = 'rgba(55,40,20,.8)'; ctx.lineWidth = 1.5; for (const s of [-1, 1]) { ctx.beginPath(); ctx.moveTo(X(0), Yp(s * hw0)); ctx.lineTo(X(Bs), Yp(s * W0 / 2)); ctx.stroke(); } ctx.restore();
    // garis pantai dan tepi laut sabuk
    ctx.strokeStyle = '#5d4630'; ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(X(0), 0); ctx.lineTo(X(0), H); ctx.stroke();
    ctx.save(); ctx.setLineDash([4, 4]); ctx.strokeStyle = 'rgba(255,255,255,.9)'; ctx.lineWidth = 1.5; ctx.beginPath(); ctx.moveTo(X(Bs), 0); ctx.lineTo(X(Bs), H); ctx.stroke(); ctx.restore();
    // butir aliran: kecepatan setempat dari kontinuitas (arus makin lebar, makin lambat)
    const hw = (s) => (s <= Ld ? hw0 : hw0 + kj * (s - Ld)), vLok = (s) => D.v * hw0 / hw(s);
    st.mgPart = st.mgPart || []; while (st.mgPart.length < 170) st.mgPart.push({ s: sMin + Math.random() * (sMax - sMin), u: -0.92 + 1.84 * Math.random(), c: 0.8 + 0.4 * Math.random(), k: st.mgPart.length });
    const kini = jamVis, dts = st.mgT !== undefined && kini >= st.mgT ? Math.min(0.4, (kini - st.mgT) / 1000) : 0; st.mgT = kini;
    ctx.strokeStyle = 'rgba(255,255,255,.95)'; ctx.lineCap = 'round';
    for (const p of st.mgPart) {
      const vv = vLok(p.s) * (Math.abs(p.u) < (D.bb / 2) / hw0 ? 1.15 : 0.9) * p.c; p.s += vv * dts * 22;
      if (p.s > sMax) { p.s = sMin + Math.random() * 12; p.u = -0.92 + 1.84 * Math.random(); continue; }
      const al = Math.max(0, Math.min(1, (p.s - sMin) / 25, (sMax - p.s) / (0.45 * (sMax - Ld)))), x = X(p.s), yy = Yp(p.u * hw(p.s)), ang = Math.atan2(Yp(p.u * hw(p.s + 4)) - yy, X(p.s + 4) - x);
      ctx.globalAlpha = al; if (p.k % 6 === 0) { ctx.lineWidth = 1.6; glif(x, yy, ang, Math.max(6, Math.min(16, 4 + vv * 6))); } else { const Lg = Math.min(11, 2 + vv * 4.5); ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(x - Math.cos(ang) * Lg, yy - Math.sin(ang) * Lg); ctx.lineTo(x, yy); ctx.stroke(); }
    }
    ctx.globalAlpha = 1; ctx.lineCap = 'butt';
    // nama
    halo(T('daratan'), (x0 + X(0)) / 2, 13, 'center', '#5d4630'); halo(T('sabuk mangrove'), (X(0) + X(Bs)) / 2, 13, 'center', '#1b5e20'); halo(T('laut'), (X(Bs) + W) / 2, 13, 'center', '#0b3c66');
    halo(T('garis pantai'), X(0) + 4, H - 12, 'left', '#5d4630'); halo(T('tepi laut sabuk'), X(Bs) + 4, H - 12, 'left', '#0b3c66');
    for (const [s, t] of [[-1, 'dinding mangrove kiri'], [1, 'dinding mangrove kanan']]) halo(T(t), X(Ld * 0.38), Yp(s * (hw0 + D.Bd / 2)), 'center', '#ffffff', null, true);
    halo(ukur ? TF('tanpa dinding arus menyebar selebar W₀ = {0} m', fmt(W0, 0)) : T('tanpa dinding: arus menyebar'), X(Bs) + 8, Yp(-W0 / 2) - 10, 'left', '#ffffff', F11, true);
    halo(TF('Q25 = {0} m³/s', fmt(D.Q, 0)), x0 + 6, Yp(hw0) - 12, 'left', '#ffffff', F11, true);
    const BJ = st.mgBaji || {}; if (BJ.sB < Ld) halo(T('baji mangrove sampai tepi corong'), X(Ld) - 4, Yp(hw0 + BJ.eL) + 30, 'right', '#1b5e20', F11);
    if (ukur) {
      garisUkur(X(0) + 30, Yp(-hw0), X(0) + 30, Yp(hw0), 'W = ' + fmt(D.W, 0) + ' m', '#ffeb3b', 1, true);
      garisUkur(X(0) - 12, Yp(hw0), X(0) - 12, Yp(hw0 + D.Bd), 'Bd = ' + fmt(D.Bd, 0) + ' m', '#c62828', -1);
      if (BJ.sB < Ld) { const yS = Yp(hw0 + D.Bd) + 16; garisUkur(X(0), yS, X(BJ.sB), yS, 's* = ' + fmt(BJ.sB, 0) + ' m', '#c62828', 1); ctx.save(); ctx.strokeStyle = 'rgba(198,40,40,.6)'; ctx.setLineDash([2, 3]); ctx.beginPath(); ctx.moveTo(X(BJ.sB), Yp(hw0 + D.Bd)); ctx.lineTo(X(BJ.sB), yS + 4); ctx.stroke(); ctx.restore(); }
      const yL = Yp(-(hw0 + Math.max(D.Bd, (st.mgBaji || {}).eL || 0))) - 14; garisUkur(X(0), yL, X(Ld), yL, 'Ld = ' + fmt(Ld, 0) + ' m', '#c62828');
      halo(T('dinding berhenti di tepi zona mangrove'), X(Ld * 0.4), yL + 13, 'center', '#c62828', F11);
      { const xw = X(Bs) + 10; ctx.save(); ctx.strokeStyle = '#ffffff'; ctx.fillStyle = '#ffffff'; ctx.lineWidth = 1.2; ctx.beginPath(); ctx.moveTo(xw, Yp(-W0 / 2)); ctx.lineTo(xw, Yp(W0 / 2)); ctx.stroke(); for (const [y, sg] of [[Yp(-W0 / 2), 1], [Yp(W0 / 2), -1]]) { ctx.beginPath(); ctx.moveTo(xw, y); ctx.lineTo(xw - 4, y + sg * 7); ctx.lineTo(xw + 4, y + sg * 7); ctx.closePath(); ctx.fill(); } ctx.restore(); }
      halo(TF('alur rendah {0} m', fmt(D.bb, 1)), X(Ld * 0.7), Yp(0), 'center', '#ffffff', F11, true);
    }
    if (ukurMA) {
      halo(TF('v = {0} m/s', fmt(D.v, 2)), X(Ld * 0.5), Yp(hw0 * 0.6), 'center', '#ffffff', null, true);
      halo(TF('tanpa dinding v₀ = {0} m/s', fmt(D.v0, 2)), X(Bs) + 8, Yp(W0 / 2) + 12, 'left', '#ffffff', F11, true);
      halo(TF('muka air di garis pantai +{0} m (naik {1} m)', fmt(D.zp, 2), fmt(D.dz, 2)), X(0) - 6, Yp(-hw0) - 12, 'right', '#0b4f8a', F11);
    }
  }
  function isiBagianBd() {
    const b = st.b, ib = b.bagian ? b : b.induk ? BANGUNAN.find((x) => x.id === b.induk) : null, ada = !!(ib && ib.bagian); $('kotakBagianBd').hidden = !ada; if (!ada) return;
    const anak = BANGUNAN.find((x) => x.id === ib.bagian), box = $('pilihBagianBd'); box.innerHTML = '';
    [[ib, 'Bendung', 'mercu di pertemuan dua cabang, kolam olak dan intake'], [anak, 'Kolam retensi', 'kolam dalam alur di hulu bendung, tampungan dan tanggul keliling']].forEach(([x, t, ket]) => {
      if (!x) return; const bt = document.createElement('button'); bt.innerHTML = '<b>' + T(t) + '</b><span class="kecil">' + T(ket) + '</span>'; if (x === b) bt.classList.add('aktif');
      bt.onclick = () => { if (x === st.b) return; berhenti(); sibuk('Membuka bangunan dan menghitung ulang…', () => bukaBangunan(x)); };
      box.appendChild(bt);
    });
  }
  // kondisi endapan dari sel Excel: '03_SABO'!Y5 (KONDISI_SABO) berisi "penuh" atau "baru"
  const SEL_KONDISI = { sabo: ['03_SABO', 'Y5'], checkdam: ['04_CHECKDAM', 'J5'] };
  function cariLangkah(S, re) { const g = window.WB[S] || []; for (let r = 0; r < g.length; r++) { const a = g[r] && g[r][0]; const m = typeof a === 'string' && /^LANGKAH (\d+) \(([A-Z])\)/.exec(a); if (m && re.test(a)) return { n: +m[1], huruf: m[2] }; } return { n: 0, huruf: '' }; }
  function isiKondisi() {
    const b = st.b; const kd = SEL_KONDISI[b.jenis]; $('kotakKondisi').hidden = !kd; $('kotakKondisiTabel').hidden = !kd; if (!kd) return;
    const box = $('pilihKondisi'); box.innerHTML = '';
    const aktif = st.kondisi[b.id] || String(book.A(kd[0], kd[1]) || 'penuh');
    [['penuh', 'Penuh endapan', 'kondisi desain, tampungan sudah terisi sedimen'], ['baru', 'Baru selesai dibangun', 'belum ada endapan, tampungan masih kosong']].forEach(([k, t, ket]) => {
      const bt = document.createElement('button'); bt.innerHTML = '<b>' + T(t) + '</b><span class="kecil">' + T(ket) + '</span>';
      if (k === aktif) bt.classList.add('aktif');
      bt.onclick = () => { st.kondisi[b.id] = k; berhenti(); if (cf.jalan) $('cfdPutar').click(); sibuk('Menghitung ulang…', () => { segar(); isiKondisi(); st.t = waktuPuncak(); gambar(0); }); };
      box.appendChild(bt);
    });
    const LB = cariLangkah(kd[0], /\bbaru\b.*\bpenuh\b/i); const nL = LB.n; // langkah 'baru dibanding penuh' dicari dari judulnya (03 langkah J, 04 langkah G)
    $('ketKondisi').textContent = (b.jenis === 'sabo' ? T(aktif === 'baru' ? 'Sabo baru: air hulu tertahan datar di belakang tubuh sabo, tampungan kendali masih kosong. Lama terisi penuh dan sedimen yang tertahan per banjir ada di langkah {0} lembar 03.' : 'Sabo penuh: dasar hulu sudah naik menjadi lereng endapan dari mercu (kondisi desain lembar 03).')
      : T(aktif === 'baru' ? 'Checkdam baru: air hulu tertahan datar di belakang tubuh checkdam, tampungan masih kosong. Sedimen yang tertahan per banjir dan lama terisi ada di langkah {0} lembar 04.' : 'Checkdam penuh: dasar hulu sudah naik menjadi lereng endapan ½·I0 dari mercu (kondisi desain lembar 04).')).replace('{0}', LB.huruf);
    const R = tabelLangkah(kd[0], (n, kep) => (n === nL ? kep[b.pilih] || kep[b.id] || kep['Tipe standar'] || 0 : 0));
    $('kondisiTabel').innerHTML = R.h;
  }
  function isiKala() {
    const b = st.b; const box = $('pilihKala'); box.innerHTML = ''; let opsi = [];
    if (b.seriKol || (b.seriR && window.WB[SR])) opsi = (b.seriR && window.WB[SR] ? ['Q2', 'Q25', 'Q50', 'Q100', 'Q1000', 'PMF'] : ['Q25', 'Q100', 'Q1000', 'PMF']).map((k) => ({ k, t: k === 'PMF' ? 'Banjir maksimum boleh jadi (PMF)' : (KALA.find((x) => x.k === k) || {}).teks || k, s: TF('masuk {0} m³/s', fmt((({ I, Ipk }) => Ipk || Math.max(...I))(seriWaktu(b, k)), 0)) + (k === 'Q25' ? ' (' + T('desain kota') + ')' : k === 'PMF' ? ' (' + T('cek pelimpah') + ')' : '') }));
    else if (b.jenis === 'bendungan') opsi = [{ k: 'Q25', t: 'Banjir 25 tahunan', s: T('banjir desain untuk kota') }, { k: 'Q1000', t: 'Banjir 1000 tahunan', s: T('cek keamanan bendungan') }];
    else if (b.jenis === 'kolam' && st.ser.kalaAda && st.ser.kalaAda.length) opsi = st.ser.kalaAda.map((k) => { const K = KALA.find((x) => x.k === k); return { k, t: K ? K.teks : k, s: fmt(b.kolamBd ? (seriKolamBd(k) || { Ipk: NaN }).Ipk : st.ser.revisi ? seriKolamR(b, k).Ipk : b.seriJudul.Q ? Math.max(...seriJudul(b, k).Qs) : puncakMasukKolam(b, k), 0) + ' m³/s' + (k === 'Q25' ? ' (' + T('desain') + ')' : '') }; });
    else if (b.jenis === 'kolam') opsi = [{ k: 'Q25', t: 'Banjir 25 tahunan', s: T('banjir desain kolam') }];
    else if (b.jenis === 'floodway') opsi = (st.ser.kalaAda || []).map((k) => { const K = KALA.find((x) => x.k === k); return { k, t: K ? K.teks : k, s: TF('sungai {0} m³/s', fmt(Math.max(...(b.fwR && window.WB[SF] ? (seriFwRevisi(k) || { Qs: [0] }).Qs : bacaDeret('09_FLOODWAY', 'Q sungai ' + k))), 0)) + (k === 'Q25' ? ' (' + T('desain') + ')' : '') }; });
    else if (b.jenis === 'tanggul') {
      opsi = [{ k: 'D', t: T('Desain') + ' ' + fmt(num(book.A('10_TANGGUL', b.kol + '20')), 0) + ' m³/s', s: T('Q25 setelah ada bendungan') }]
        .concat(['Q2', 'Q25', 'Q100'].map((k) => ({ k, t: KALA.find((x) => x.k === k).teks, s: fmt(debitKala(b, k), 0) + ' m³/s ' + T('tanpa bendungan') })));
    } else opsi = KALA.map((K) => ({ k: K.k, t: K.teks, s: fmt(debitKala(b, K.k), 1) + ' m³/s' + (K.k === b.qDesain ? ' (' + T('desain') + ')' : '') }));
    $('kotakKala').hidden = !opsi.length;
    const aktif = st.ser.kunci;
    for (const o of opsi) {
      const bt = document.createElement('button'); bt.innerHTML = '<b>' + T(o.t) + '</b><span class="kecil">' + o.s + '</span>';
      if (o.k === aktif) bt.classList.add('aktif');
      bt.onclick = () => { st.kala[b.id] = o.k; if (cf.jalan) $('cfdPutar').click(); sibuk('Menghitung ulang kala ulang dan menyiapkan CFD…', () => { segar(); isiKala(); if (!st.main) { st.t = waktuPuncak(); gambar(0); } }); };
      box.appendChild(bt);
    }
    const K = KALA.find((x) => x.k === aktif);
    $('ketKala').textContent = K ? TF('Artinya {0}. Hidrograf dari HEC-HMS (hujan 4 jam).', T(K.ket)) : aktif === 'PMF' ? T('Artinya banjir terbesar yang secara fisik mungkin terjadi. Dipakai untuk cek pelimpah dan jagaan bendungan urugan (SNI 3432:2020). Hidrograf dari HEC-HMS.') : (b.jenis === 'tanggul' ? T('Debit desain sudah memperhitungkan bendungan Latuppa di hulu.') : '');
  }
  function isiTepi() {
    const b = st.b; const J = JENIS[tipe(b)];
    const ada = st.tepiDesain !== null && J.tepi && b.jenis !== 'tanggul' && b.jenis !== 'kolam';
    $('kotakTepi').hidden = !ada;
    if (!ada) return;
    $('tepiJudul').textContent = T(J.tepi); $('tepiApa').textContent = T(J.tepiApa);
    const v = st.tepi[b.id] || 0; $('tepi').value = v;
    $('tepiNilai').textContent = TF('{0} m di atas dasar sungai', fmt(st.tepiDesain + v, 2));
    $('tepiSelisih').textContent = Math.abs(v) < 1e-9 ? T('sama dengan desain') : TF(v > 0 ? 'naik {0} m dari desain' : 'turun {0} m dari desain', fmt(Math.abs(v), 1));
  }
  $('tepi').addEventListener('input', (e) => { st.tepi[st.b.id] = +e.target.value; isiTepi(); hitungView(); gambar(0); });

  function isiUkuran() {
    const b = st.b; const k = KARTU[tipe(b)]; const box = $('ukuran'); box.innerHTML = '';
    st.selisih[b.id] = st.selisih[b.id] || {};
    let lewatR = false;
    if (b.fwR && window.WB[SF]) { const p = document.createElement('p'); p.className = 'kecil'; p.textContent = T('Floodway mengikuti Excel desain akhir (lembar 01 dan 02). Ukurannya diubah lewat sel kuning di kotak Desain akhir di bawah.'); box.appendChild(p); isiUkuranNilai(); return; }
    for (const r of k.ukuran) {
      const daftar = daftarSelisih(r); if (!daftar.length) continue;
      if (b.seriR && /lubang|pelimpah/i.test(String(book.A(D, 'B' + r)))) { lewatR = true; continue; } // ukuran ini mengikuti Excel desain akhir lembar 03
      const i0 = st.selisih[b.id][r] !== undefined ? st.selisih[b.id][r] : indeksNol(r);
      const label = String(book.A(D, 'B' + r));
      const div = document.createElement('div'); div.className = 'geser';
      div.innerHTML = '<div>' + T(label) + '</div><input type="range" min="0" max="' + (daftar.length - 1) + '" step="1" value="' + i0 + '"><div class="nilai" data-r="' + r + '"></div>';
      div.querySelector('input').addEventListener('input', (e) => { st.selisih[b.id][r] = +e.target.value; clearTimeout(st.tundaGeser); st.tundaGeser = setTimeout(() => sibuk('Menghitung ulang…', segar), 220); }); // dihitung setelah berhenti menggeser
      box.appendChild(div);
    }
    if (lewatR) { const p = document.createElement('p'); p.className = 'kecil'; p.textContent = T('Ukuran pelimpah dan lubang mengikuti Excel desain akhir (lembar 03): banjir lewat pelimpah, lubang tanpa pintu hanya untuk air baku.'); box.appendChild(p); }
    isiUkuranNilai();
  }
  function isiUkuranNilai() {
    document.querySelectorAll('#ukuran .nilai').forEach((el) => {
      const r = +el.dataset.r; const dipakai = book.A(D, 'C' + r); const sel = num(book.A(D, 'D' + r));
      el.innerHTML = fmt(num(dipakai)) + '<span class="kecil">' + (Math.abs(sel) < 1e-9 ? T('desain resmi') : TF('{0} dari desain', (sel > 0 ? '+' : '') + fmt(sel))) + '</span>';
      el.classList.toggle('ubah', Math.abs(sel) > 1e-9);
    });
  }
  // rumus, syarat dan sumber dari kolom Rumus dan Sumber di lembar Excel asal
  const INFO = (window.WBX && window.WBX.info) || {};
  // tampilan rumus: X_abc menjadi X dengan subskrip abc (tanpa garis bawah)
  function rumus(t) {
    t = String(t); if (t.indexOf('182.021') >= 0) t = tanpaKode(t); t = namaH10(t); if (idAktif === 'BDL10') t = kataBendung(t);
    // nama lembar Excel (mis. 14_RINGKASAN_CEK, 90_BANTU_GAMBAR) dilindungi dari subskrip
    const lind = []; t = String(t).replace(/\b(?:\d{2}|DATA)_[A-Z][A-Z0-9_]*/g, (m) => { lind.push(m); return '\u0000' + (lind.length - 1) + '\u0000'; });
    return esc(t).replace(/([A-Za-zΑ-Ωα-ωΔΣ'’)\]])_\{([^}]+)\}/g, '$1<sub>$2</sub>').replace(/([A-Za-zΑ-Ωα-ωΔΣ'’)\]])_([A-Za-z0-9α-ω,]+?)(?=[^A-Za-z0-9α-ω]|$)/g, (m, a, b) => a + '<sub>' + b.replace(/,$/, '') + '</sub>' + (b.endsWith(',') ? ',' : '')).replace(/\u0000(\d+)\u0000/g, (m, i) => esc(lind[+i]));
  }
  function ketBaris(kunci, cek) {
    const x = INFO[INFO[kunci]]; if (!x) return '';
    let h = '';
    if (cek) { if (x.f || x.r) h += '<div class="ket"><b>' + T('Syarat') + ':</b> ' + rumus(T(x.r && /[≤≥<>]/.test(x.r) ? x.r : (x.f || x.r))) + '</div>'; }
    else if (x.r || x.f) h += '<div class="ket"><b>' + T('Rumus') + ':</b> ' + rumus(x.r && x.f && x.r !== x.f ? T(x.r) + '  (' + x.f + ')' : T(x.r || x.f)) + '</div>';
    if (x.d) h += '<div class="ket sumber"><b>' + T('Sumber') + ':</b> ' + rumus(T(x.d)) + '</div>';
    return h ? '<div class="keterangan">' + h + '</div>' : '';
  }
  const ANGKA_BD = [/^Panjang kolam di dalam batas/, /^Luas muka air efektif/, /^Elevasi lantai kolam/, /^Tinggi mercu Bd/, /^Tampungan normal/, /^Debit puncak masuk Q25/, /^Debit puncak keluar Q25/, /^Debit puncak masuk Q100/, /^Debit puncak keluar Q100/, /^Muka air kolam maksimum Q100/, /^Tampungan banjir terpakai Q100/, /^Tinggi tanggul maksimum/, /^Panjang tanggul keliling/];
  function isiAngka() {
    const k = KARTU[tipe(st.b)]; const tb = $('angka'); let h = '';
    if (st.b.kolamBd) { for (const re of ANGKA_BD) { const r = barisBd(re); if (r < 0) continue; const v = num(book.get(S02, r, 7)), sat = String(window.WB[S02][r][8] == null ? '' : window.WB[S02][r][8]); if (!isFinite(v)) continue;
        h += '<tr><td>' + rumus(T(String(window.WB[S02][r][0]))) + ' <span class="kecil lembar-cek">' + T('Excel desain lembar 02 langkah 13') + '</span></td><td>' + fmt(v, Math.abs(v) < 10 ? 2 : undefined) + (sat && sat !== 'Rp' ? ' ' + esc(sat) : '') + '</td></tr>'; }
      tb.innerHTML = h; return; }
    for (let r = k.angka[0]; r <= k.angka[1]; r++) {
      const lab = book.A(D, 'B' + r); let v = book.A(D, 'C' + r); if (!lab) continue;
      const vr = angkaRevisi(st.b, String(lab)); if (vr !== null && !isFinite(vr)) continue; if (vr !== null) { v = vr; h += '<tr><td>' + rumus(T(String(lab).replace(/^Lubang dasar/, 'Lubang air baku'))) + ' <span class="kecil lembar-cek">' + T(st.b.fwR ? 'Excel desain akhir lembar 01' : 'Excel desain akhir lembar 03') + '</span></td><td>' + fmt(v) + '</td></tr>'; continue; }
      h += '<tr><td>' + rumus(T(lab)) + ketBaris('D' + r, false) + '</td><td' + (typeof v === 'string' && v.length > 24 ? ' class="teks"' : '') + '>' + (typeof v === 'number' ? fmt(v) : T(String(v))) + '</td></tr>';
    }
    tb.innerHTML = h;
  }
  function isiCek() {
    const [lem, pre] = st.b.cek; const S = '14_RINGKASAN_CEK'; const adaSolusi = (TAMBAHAN[st.b.id] || []).some((x) => x[0] <= 3); const g = window.WB[S]; let h = ''; let n = 0, m = 0; const pre0 = Array.isArray(pre) ? pre[0] : pre;
    const lain = st.b.cekLain || []; // cek bangunan ini di lembar lain (SF kering, FEM, drainase, neraca air, Bishop, detail kolam)
    for (let r = 5; r < g.length; r++) {
      const lemR = book.get(S, r, 1); const d = String(book.get(S, r, 2)); let pk, tag = '';
      if (lemR === lem) {
        const pres = Array.isArray(pre) ? pre : [pre]; pk = pres.find((q) => q && d.startsWith(q));
        if (pre && !pk) continue;
        if (!pre && st.b.id === 'CD' && !/^(Checkdam|Sumur|57)/.test(d)) continue;
      } else {
        const L = lain.find(([l, p]) => l === lemR && (Array.isArray(p) ? p : [p]).some((q) => d.startsWith(q))); if (!L) continue;
        pk = (Array.isArray(L[1]) ? L[1] : [L[1]]).find((q) => d.startsWith(q)); tag = ' <span class="kecil lembar-cek">' + TF('lembar {0}', esc(lemR)) + '</span>';
      }
      const s = book.get(S, r, 3); const ya = book.get(S, r, 4) === 'YA'; const saran = book.get(S, r, 5);
      n++; if (ya) m++;
      h += '<li class="' + (ya ? 'tidak' : 'ok') + '"><span class="t">' + rumus(gantiH(T((pk && (tag || pk === pre0 || !st.b.seriKol) ? d.slice(pk.length) : d).trim()))) + tag + (ya && saran ? '<span class="saran">' + T('Saran') + ': ' + rumus(T(saran)) + '</span>' : '') + (ya && adaSolusi ? '<span class="saran solusi">' + T('Solusi sudah dihitung di Analisis tambahan (lembar 17) di bawah.') + '</span>' : '') + '</span><span class="s">' + (typeof s === 'number' ? fmt(s) : rumus(T(String(s)))) + '</span></li>';
    }
    $('cek').innerHTML = h; $('cekRingkas').textContent = m ? TF('{0} dari {1} perlu tindakan', m, n) : TF('semua {0} aman', n);
  }


  // ---------- Analisis tambahan (lembar 17) ----------
  const S17 = '17_ANALISIS_TAMBAHAN';
  const F17 = (window.WBX && window.WBX.f17) || {};
  const kolNo = (h) => h.charCodeAt(0) - 64;
  function sel17(r, c) { const v = book.get(S17, r - 1, c - 1); return XL.isErr(v) ? '' : v; }
  function teks17(r, c) { const g = window.WB[S17][r - 1]; const v = g ? g[c - 1] : null; const t = v == null ? '' : (typeof v === 'string' && v[0] === '=' ? sel17(r, c) : v); return typeof t === 'string' ? T(t) : t; }
  function nilai17(r, h) {
    const a = h + r; const f = F17[a] || [0, 0, undefined]; const v = sel17(r, kolNo(h));
    if (f[0]) return '<input type="number" step="any" class="masuk17" data-a="' + a + '" value="' + (typeof v === 'number' ? +v.toPrecision(10) : '') + '">';
    if (typeof v === 'number') return f[1] ? fmt(v * 100, f[2] === null || f[2] === undefined ? 1 : f[2]) + ' %' : fmt(v, f[2] === null ? undefined : f[2]);
    if (/^(AMAN|OK)$/.test(v)) return '<span class="lencana ok">' + T(v) + '</span>';
    if (/^(TIDAK AMAN|belum)$/.test(v)) return '<span class="lencana tidak">' + T(v) + '</span>';
    return rumus(T(v));
  }
  function kolomKepala(L, nama) { for (let c = 1; c <= 19; c++) if (String(teks17(L.kepala, c)).trim() === T(nama)) return c; return 0; }
  // ---------- jaring alir (15_JARING_ALIR) ----------
  const JA = '15_JARING_ALIR';
  // lembar jaring alir dihapus dari Excel: kotak hanya tampil bila lembarnya ada
  const JARING_NO = window.WB[JA] ? { La: 1, Lb: 2, Ba: 3, Bb: 4, Bc: 5, BGU: 6, BGD: 7, } : {};
  function pasangJaring(b) {
    const no = JARING_NO[b.id]; if (!no) return; book.setA(JA, 'C7', no);
    const u = (st.jar || {})[b.id] || {}; for (const a in u) book.setA(JA, a, u[a]);
  }
  function pilihanBaris(sh, r) { const g = window.WB[sh][r - 1] || []; const o = []; for (let c = 26; c < g.length; c++) { if (g[c] == null || g[c] === '') break; o.push(g[c]); } return o; }
  function isiJaring() {
    const b = st.b; const kotak = $('kotakJaring'); const no = JARING_NO[b.id];
    kotak.hidden = !no; if (!no) return;
    const N = (a) => num(book.A(JA, a));
    // kendali
    const kend = [['C8', 'Jumlah penurunan ekipotensial N_d'], ['C9', 'Tebal lapisan lolos air T (m)'], ['C10', 'Kotak terpilih: saluran aliran ke i'], ['C11', 'Kotak terpilih: penurunan ke j']];
    $('kendaliJaring').innerHTML = kend.map(([a, lab]) => { const r = +a.slice(1); const v = book.A(JA, a); return '<label>' + rumus(T(lab)) + '<select data-sel="' + a + '">' + pilihanBaris(JA, r).map((o) => '<option' + (String(o) === String(v) ? ' selected' : '') + '>' + o + '</option>').join('') + '</select></label>'; }).join('');
    $('kendaliJaring').querySelectorAll('select').forEach((el) => el.onchange = () => { st.jar = st.jar || {}; st.jar[b.id] = st.jar[b.id] || {}; st.jar[b.id][el.dataset.sel] = +el.value; sibuk('Menghitung…', () => { pasang(b); isiJaring(); }); });
    $('jaringRingkas').innerHTML = rumus(TF('N_f = {0}, debit rembesan q = {1} m³/s/m', fmt(N('C60'), 2), fmtE(N('C75'))));
    gambarJaring();
    // tabel langkah 1 sampai 7
    const g = window.WB[JA]; let h = '';
    for (let r = 42; r <= g.length; r++) {
      const A = book.A(JA, 'A' + r); if (A == null || A === '') continue;
      const sA = String(A);
      if (/^LANGKAH/.test(sA)) { h += (h ? '</table>' : '') + '<div class="sf-grup">' + rumus(T(sA)) + '</div><table class="t17">'; continue; }
      if (sA === 'Uraian') continue;
      const B = book.A(JA, 'B' + r), C = book.A(JA, 'C' + r), Dd = book.A(JA, 'D' + r), E = book.A(JA, 'E' + r), F = book.A(JA, 'F' + r);
      if (C == null || C === '') { h += '<tr class="subjudul"><td colspan="3">' + rumus(T(sA)) + '</td></tr>'; continue; }
      const nil = typeof C === 'number' ? (Math.abs(C) > 0 && Math.abs(C) < 0.001 ? fmtE(C) : fmt(C)) : rumus(T(String(C)));
      h += '<tr><td>' + rumus(T(sA)) + (B ? ' <i>' + rumus(String(B)) + '</i>' : '') + (E ? '<div class="rumus">' + rumus(T(String(E))) + '</div>' : '') + (F ? '<div class="sumber">' + rumus(T(String(F))) + '</div>' : '') + '</td><td class="nilai">' + nil + '</td><td class="satuan">' + esc(Dd || '') + '</td></tr>';
    }
    document.querySelector('#kotakJaring .isiJaring').innerHTML = h + '</table>';
  }
  function fmtE(v) { if (!isFinite(v)) return '–'; if (v === 0) return '0'; const e = Math.floor(Math.log10(Math.abs(v))); const m = v / Math.pow(10, e); return fmt(m, 2) + '×10' + String(e).replace('-', '⁻').replace(/\d/g, (d) => '⁰¹²³⁴⁵⁶⁷⁸⁹'[d]); }
  function gambarJaring() {
    const c = $('kanvasJaring'); const W = c.clientWidth, H = c.clientHeight; const r = window.devicePixelRatio || 1;
    c.width = W * r; c.height = H * r; const x = c.getContext('2d'); x.setTransform(r, 0, 0, r, 0, 0); x.clearRect(0, 0, W, H);
    const N = (a) => num(book.A(JA, a));
    const a = N('C48'), Tt = N('C52'), dH = N('C46'), Nd = N('C56'), D = N('C57'), um = N('C59');
    const ii = N('C79'), jj = N('C80'), xc = N('C87'), yc = N('C88'), hh = N('C89');
    const xm = a * Math.cosh(um) * 1.08, ytop = dH + 2, ybot = -Tt - 1.5;
    const sx = Math.min((W - 60) / (2 * xm), (H - 40) / (ytop - ybot)); const ox = W / 2, oy = 20 + ytop * sx;
    const X = (v) => ox + v * sx, Y = (v) => oy - v * sx;
    // tanah lolos air dan lapisan kedap
    x.fillStyle = '#efe3c8'; x.fillRect(X(-xm), Y(0), 2 * xm * sx, Tt * sx);
    x.fillStyle = '#8d8577'; x.fillRect(X(-xm), Y(-Tt), 2 * xm * sx, (ybot + Tt) * -sx);
    x.strokeStyle = '#5d4037'; x.lineWidth = 1; for (let k = -xm; k < xm; k += 1.2) { x.beginPath(); x.moveTo(X(k), Y(-Tt)); x.lineTo(X(k + 0.8), Y(-Tt - 0.8)); x.stroke(); }
    // air hulu dan hilir
    x.fillStyle = 'rgba(70,140,210,.55)'; x.fillRect(X(-xm), Y(dH), (xm - a) * sx, dH * sx); x.fillRect(X(a), Y(0.05), (xm - a) * sx, 0.05 * sx + 2);
    x.strokeStyle = '#0b4f8a'; x.lineWidth = 1.5; x.beginPath(); x.moveTo(X(-xm), Y(dH)); x.lineTo(X(-a), Y(dH)); x.stroke();
    // kotak terpilih
    const u0 = (ii - 1) * D, u1 = Math.min(ii * D, um), v1 = Math.PI - (jj - 1) * D, v0 = Math.PI - jj * D;
    const P = (u, v) => [a * Math.cosh(u) * Math.cos(v), -a * Math.sinh(u) * Math.sin(v)];
    x.beginPath(); const tepi = []; for (let k = 0; k <= 12; k++) tepi.push(P(u0, v1 + (v0 - v1) * k / 12)); for (let k = 0; k <= 12; k++) tepi.push(P(u0 + (u1 - u0) * k / 12, v0)); for (let k = 0; k <= 12; k++) tepi.push(P(u1, v0 + (v1 - v0) * k / 12)); for (let k = 0; k <= 12; k++) tepi.push(P(u1 + (u0 - u1) * k / 12, v1));
    tepi.forEach(([p, q], k) => (k ? x.lineTo(X(p), Y(q)) : x.moveTo(X(p), Y(q)))); x.closePath(); x.fillStyle = 'rgba(255,214,0,.75)'; x.fill();
    // garis aliran (u tetap)
    x.lineWidth = 1.4; x.strokeStyle = '#c62828';
    const nu = []; for (let k = 0; k * D < um - 1e-9; k++) nu.push(k * D); nu.push(um);
    for (const u of nu) { x.beginPath(); for (let k = 0; k <= 120; k++) { const [p, q] = P(u, Math.PI * k / 120); k ? x.lineTo(X(p), Y(q)) : x.moveTo(X(p), Y(q)); } x.stroke(); }
    // ekipotensial (v tetap)
    x.strokeStyle = '#1565c0'; x.lineWidth = 1.2;
    for (let k = 0; k <= Nd; k++) { const v = Math.PI - k * D; x.beginPath(); for (let m = 0; m <= 60; m++) { const [p, q] = P(um * m / 60, v); m ? x.lineTo(X(p), Y(q)) : x.moveTo(X(p), Y(q)); } x.stroke(); }
    // lantai bangunan
    x.fillStyle = '#9aa1a8'; x.fillRect(X(-a), Y(1), 2 * a * sx, sx); x.strokeStyle = '#38424c'; x.lineWidth = 1; x.strokeRect(X(-a), Y(1), 2 * a * sx, sx);
    // muka tanah
    x.strokeStyle = '#6d4c41'; x.lineWidth = 1.5; x.beginPath(); x.moveTo(X(-xm), Y(0)); x.lineTo(X(xm), Y(0)); x.stroke();
    // pipa piezometer
    if (isFinite(xc) && isFinite(yc) && isFinite(hh)) {
      const w = 6; x.fillStyle = 'rgba(255,255,255,.9)'; x.fillRect(X(xc) - w / 2, Y(Math.max(hh, 1.2) + 0.6), w, (Math.max(hh, 1.2) + 0.6 - yc) * sx);
      x.fillStyle = '#1e88e5'; x.fillRect(X(xc) - w / 2, Y(hh), w, (hh - yc) * sx); x.strokeStyle = '#1d2733'; x.strokeRect(X(xc) - w / 2, Y(Math.max(hh, 1.2) + 0.6), w, (Math.max(hh, 1.2) + 0.6 - yc) * sx);
      x.fillStyle = '#1d2733'; x.beginPath(); x.arc(X(xc), Y(yc), 3.5, 0, 2 * Math.PI); x.fill();
      x.font = '12px Segoe UI, Arial'; x.fillStyle = '#0b4f8a'; x.textAlign = 'left'; const lab = 'h = ' + fmt(hh, 2) + ' m, h\u209A = ' + fmt(hh - yc, 2) + ' m'; x.lineWidth = 3; x.strokeStyle = 'rgba(255,255,255,.9)'; x.strokeText(lab, X(xc) + 8, Y(yc) - 8); x.fillText(lab, X(xc) + 8, Y(yc) - 8);
    }
    // notasi angka: nomor penurunan (biru), nomor saluran aliran (merah), kotak terpilih, titik cek gradien keluar
    const bulat = (px, py, t, warna) => { x.beginPath(); x.arc(px, py, 9, 0, 2 * Math.PI); x.fillStyle = '#fff'; x.fill(); x.lineWidth = 1.5; x.strokeStyle = warna; x.stroke(); x.fillStyle = warna; x.font = 'bold 11px Segoe UI, Arial'; x.textAlign = 'center'; x.textBaseline = 'middle'; x.fillText(t, px, py + 0.5); x.textBaseline = 'alphabetic'; };
    const uLab = Math.min(D * 1.5, um * 0.45);
    for (let k = 1; k <= Nd; k++) { const [p, q] = P(uLab, Math.PI - (k - 0.5) * D); bulat(X(p), Y(q), String(k), '#1565c0'); }
    const nSal = Math.ceil(um / D - 1e-9);
    for (let k = 1; k <= nSal; k++) { const uu = Math.min((k - 0.5) * D, (um + (k - 1) * D) / 2); const [p, q] = P(uu, Math.PI / 2); bulat(X(p) + 0, Y(q), String(k), '#c62828'); }
    // kotak terpilih
    const [pk, qk] = P((u0 + u1) / 2, (v0 + v1) / 2);
    x.font = 'bold 12px Segoe UI, Arial'; x.textAlign = 'right'; x.fillStyle = '#7a5d00'; x.lineWidth = 3; x.strokeStyle = 'rgba(255,255,255,.9)';
    const tk = T('kotak terpilih') + ' (i = ' + ii + ', j = ' + jj + ')'; x.strokeText(tk, X(pk) - 14, Y(qk) + 4); x.fillText(tk, X(pk) - 14, Y(qk) + 4);
    // titik cek gradien keluar di ujung hilir lantai
    const ie = N('C99'), fsP = N('C104');
    x.fillStyle = '#c62828'; x.beginPath(); x.moveTo(X(a) + 2, Y(0) + 2); x.lineTo(X(a) + 12, Y(0) + 22); x.lineTo(X(a) + 18, Y(0) + 16); x.closePath(); x.fill();
    x.beginPath(); x.arc(X(a), Y(0), 5, 0, 2 * Math.PI); x.fill();
    x.font = 'bold 12px Segoe UI, Arial'; x.textAlign = 'left'; x.textAlign = 'right'; const tg1 = T('titik cek piping'), tg2 = 'iₑ = ' + fmt(ie, 3) + ', FS = ' + fmt(fsP, 2); for (const [t, dy] of [[tg1, 34], [tg2, 50]]) { x.strokeText(t, W - 8, Y(0) + dy); x.fillText(t, W - 8, Y(0) + dy); }
    // titik masuk air di ujung hulu
    x.fillStyle = '#1565c0'; x.beginPath(); x.arc(X(-a), Y(0), 5, 0, 2 * Math.PI); x.fill();
    // keterangan nomor
    x.font = '12px Segoe UI, Arial'; x.textAlign = 'right'; x.fillStyle = '#1565c0'; x.fillText(T('angka biru = nomor penurunan ekipotensial j (1 di hulu)'), W - 8, 16); x.fillStyle = '#c62828'; x.fillText(T('angka merah = nomor saluran aliran i (1 dekat lantai)'), W - 8, 32);
    x.font = '12px Segoe UI, Arial'; x.fillStyle = '#1d2733'; x.textAlign = 'left';
    x.fillText(T('muka air hulu') + ' ΔH = ' + fmt(dH, 2) + ' m', X(-xm) + 6, Y(dH) - 6);
    x.fillText(T('lapisan kedap') + ' (T = ' + fmt(Tt, 1) + ' m)', X(-xm) + 6, Y(-Tt) + 16);
    x.textAlign = 'center'; x.fillText(T('lantai bangunan') + ' b = ' + fmt(2 * a, 2) + ' m', X(a * 0.55), Y(1) - 6);
    x.textAlign = 'left'; x.fillText('← ' + T('hulu'), X(-xm) + 6, H - 6); x.textAlign = 'right'; x.fillText(T('hilir') + ' →', X(xm) - 6, H - 6);
  }

  // ---------- stabilitas guling, geser, eksentrisitas, daya dukung ----------
  function blokStab(b) {
    const sh = KARTU[tipe(b)].lembar; const g = window.WB[sh]; if (!g) return null;
    const A = (i) => (g[i] && typeof g[i][0] === 'string' ? g[i][0] : '');
    const i0 = g.findIndex((r, i) => /^LANGKAH/.test(A(i)) && /Stabilitas/i.test(A(i))); if (i0 < 0) return null;
    let i1 = g.length; for (let i = i0 + 1; i < g.length; i++) if (/^LANGKAH/.test(A(i))) { i1 = i; break; }
    const kepala = g[i0 + 1] || []; const kRumus = kepala.indexOf('Rumus'), kSumber = kepala.findIndex((v) => typeof v === 'string' && /^Sumber/.test(v)), kSat = kepala.indexOf('Satuan');
    const nilai = (r) => book.A(sh, b.kol + (r + 1));
    const kasus = []; let cur = null; const param = {};
    for (let i = i0 + 2; i < i1; i++) {
      const a = A(i); if (!a) continue;
      if (/^Kasus/.test(a)) { cur = { nama: a.replace(/^Kasus\s*/, ''), baris: [], sim: {} }; kasus.push(cur); continue; }
      const sym = g[i][1]; const row = { r: i + 1, u: a, s: sym, v: nilai(i), rum: kRumus >= 0 ? g[i][kRumus] : null, sum: kSumber >= 0 ? g[i][kSumber] : null, sat: kSat >= 0 ? g[i][kSat] : null };
      if (cur) { cur.baris.push(row); if (sym) cur.sim[sym] = row.v; if (/^Status/.test(a)) cur.status = row; }
      else { if (sym) param[sym] = row.v; (param.__baris = param.__baris || []).push(row); if (/^Status/.test(a)) param.__status = row; }
    }
    for (let q = kasus.length - 1; q >= 0; q--) if (!Object.keys(kasus[q].sim).length && !kasus[q].status) kasus.splice(q, 1); // baris berawalan 'Kasus' tanpa angka (mis. 'Kasus debris berlaku?')
    if (!kasus.length) { const judul = A(i0).replace(/^LANGKAH[^.]*\.\s*/, '').replace(/\s*▸.*$/, ''); kasus.push({ nama: judul, baris: param.__baris || [], sim: param, status: param.__status }); }
    // ukuran tubuh: kemunculan terakhir simbol sebelum kasus pertama (termasuk langkah dimensi sebelumnya)
    const dim = {}; for (let i = 0; i < i1; i++) { if (kasus[0].baris.length && kasus[0].baris[0].r - 1 <= i && kasus.length > 1) break; const sym = g[i] && g[i][1]; if (typeof sym === 'string' && sym) dim[sym] = i; }
    const D = (s) => (dim[s] !== undefined ? num(nilai(dim[s])) : NaN);
    return { sh, kasus, param, D, kRumus, kSumber };
  }
  // nilai cek satu kasus stabilitas (dipakai kartu dan tabel ringkas)
  function nilaiStab(S, c) {
    const G = (s) => { const v = c.sim[s] !== undefined ? c.sim[s] : S.param[s]; return num(v); };
    const ada = (s) => c.sim[s] !== undefined || S.param[s] !== undefined;
    const Fs = ada('S') ? G('S') : ada('Fs') ? G('Fs') : ada('FK_g') ? G('FK_g') : G('FK'); const Fo = ada('FK_o') ? G('FK_o') : ada('Fo') ? G('Fo') : NaN;
    const xR = G('x_R'), e = G('e'), B = 2 * (xR + e), sig = G('σ'), qa = G('q_a');
    const lab = c.status ? String(c.status.u) : ''; const sy = (re) => { const m = re.exec(lab); return m ? parseFloat(m[1].replace(',', '.')) : NaN; };
    const FsMin = sy(/(?:S|Fs|FK_g|FK)\s*≥\s*([\d.,]+)/), FoMin = sy(/(?:FK_o|Fo)\s*≥\s*([\d.,]+)/);
    let FsMin2 = FsMin; if (!isFinite(FsMin2)) { const r = c.baris.find((x) => /^Cek .*≥/.test(String(x.u))); if (r) { const m = /≥\s*([\d.,]+)/.exec(String(r.u)); if (m) FsMin2 = parseFloat(m[1].replace(',', '.')); } }
    return { Fs, Fo, xR, e, B, sig, qa, lab, FoMin, FsMin2, status: c.status ? String(c.status.v) : '' };
  }
  // kondisi kering dari lembar 15 (K1 kering, K2 kering + gempa) untuk bangunan ini
  function sfKering(b) {
    const S15 = '15_SF_KERING', g = window.WB[S15]; const nm = ((LAIN.find((c) => c.id === 'kotakSF') || {}).nama || {})[b.id]; if (!g || !nm) return [];
    const ik = g.findIndex((r) => r && r[0] === 'Uraian'); if (ik < 0) return []; const col = g[ik].findIndex((v) => typeof v === 'string' && v.startsWith(nm[0])); if (col < 2) return [];
    let i1 = g.length; for (let i = ik + 1; i < g.length; i++) if (g[i] && typeof g[i][0] === 'string' && /^LANGKAH/.test(g[i][0])) { i1 = i; break; }
    const V = (i) => book.get(S15, i, col); const out = []; let cur = null; const par = {};
    for (let i = ik + 1; i < i1; i++) { const a = g[i] && g[i][0]; if (typeof a !== 'string') continue; const sym = g[i][1];
      if (/^Kasus K\d/.test(a)) { cur = { nama: a.replace(/^Kasus\s*/, ''), v: {} }; out.push(cur); continue; }
      if (/^Cek K\d/.test(a) && cur) { cur.cek = a; cur.status = String(V(i) || ''); continue; }
      if (typeof sym === 'string' && sym) (cur ? cur.v : par)[sym] = num(V(i)); }
    return out.map((k) => { const c = k.cek || '', m = (re) => { const x = re.exec(c); return x ? parseFloat(x[1].replace(',', '.')) : NaN; }, kq = m(/σ\s*≤\s*([\d.,]+)\s*·\s*q_a/) || 1;
      const sig = isFinite(k.v.σ_maks) ? k.v.σ_maks : Math.max(k.v.σ_hulu || 0, k.v.σ_hilir || 0), eB = /B\/4/.test(c) ? 4 : 6;
      return { nama: k.nama, Fs: k.v.FK_g, FsMin2: m(/FK_g\s*≥\s*([\d.,]+)/), Fo: k.v.FK_o, FoMin: m(/FK_o\s*≥\s*([\d.,]+)/), e: k.v.e, B: par.B, eB, sig, qa: par.q_a * kq, kq, status: k.status }; });
  }
  // tabel ringkas faktor keamanan semua kondisi (kering, muka air normal, banjir, gempa dalam satu tabel)
  function ringkasSF(b, S) {
    const baris = S.kasus.map((c) => Object.assign({ nama: c.nama, eB: 6, kq: 1 }, nilaiStab(S, c))).concat(sfKering(b).map((k) => Object.assign(k, { nama: T('lembar 15') + ': ' + k.nama })));
    const sel = (v, syarat, ok, teksSy) => (isFinite(v) ? '<td class="' + (ok ? 'ok' : 'tidak') + '"><b>' + fmt(v, 2) + '</b><span>' + teksSy + '</span></td>' : '<td class="kosong"></td>');
    let h = '<table class="sf-ringkas"><tr><th>' + T('Kondisi') + '</th><th>' + T('Geser') + '</th><th>' + T('Guling') + '</th><th>' + T('Eksentrisitas |e|') + '</th><th>' + T('Tegangan dasar σ (kPa)') + '</th><th>' + T('Status Excel') + '</th></tr>';
    for (const r of baris) {
      const lengkap = isFinite(r.e) && isFinite(r.B), aman = !/TIDAK/i.test(r.status);
      h += '<tr><td>' + rumus(T(r.nama)) + '</td>' + sel(r.Fs, r.FsMin2, !(r.Fs < r.FsMin2), isFinite(r.FsMin2) ? '≥ ' + fmt(r.FsMin2, 2) : '') + sel(r.Fo, r.FoMin, !(r.Fo < r.FoMin), isFinite(r.FoMin) ? '≥ ' + fmt(r.FoMin, 2) : '') +
        (lengkap ? sel(Math.abs(r.e), r.B / r.eB, Math.abs(r.e) <= r.B / r.eB + 1e-9, '≤ B/' + r.eB + ' = ' + fmt(r.B / r.eB, 2) + ' m') : '<td class="kosong"></td>') +
        (lengkap && isFinite(r.sig) ? sel(r.sig, r.qa, !(r.sig > r.qa), isFinite(r.qa) ? '≤ ' + (r.kq !== 1 ? fmt(r.kq, 2) + '·q_a = ' : 'q_a = ') + fmt(r.qa, 0) : '') : '<td class="kosong"></td>') +
        '<td>' + (r.status ? '<span class="lencana ' + (aman ? 'aman' : 'awas') + '">' + esc(T(r.status)) + '</span>' : '') + '</td></tr>';
    }
    return h + '</table><p class="kecil">' + T('Sel kosong = cek itu tidak menentukan untuk kondisi tersebut, jadi tidak dihitung di Excel. Kondisi kering dari lembar 15 (USACE kasus beban 1 dan 4), kondisi lain dari lembar stabilitas bangunan ini. Klik tombol kondisi di bawah untuk diagram gaya dan langkah hitungannya.') + '</p>';
  }
  // tabel SF ringkas semua bangunan (Excel 16 langkah 10: Kode, Bangunan, Bagian, Kondisi, Jenis, Nilai, Syarat, Arah, Status, Sumber)
  function sfExcel(b) {
    const sh = '16_GRAFIK_SF', g = window.WB[sh]; if (!g) return null;
    const i0 = g.findIndex((r) => r && r[0] === 'Kode' && r[4] === 'Jenis'); if (i0 < 0) return null;
    const kode = /^CD/.test(b.id) ? 'CD' : b.id, V = (i, c) => book.get(sh, i, c), out = [];
    for (let i = i0 + 1; i < g.length; i++) { const k = V(i, 0); if (!k) break; if (k !== kode) continue;
      out.push({ bagian: String(V(i, 2) || ''), kondisi: String(V(i, 3) || ''), jenis: String(V(i, 4) || ''), n: num(V(i, 5)), sy: num(V(i, 6)), arah: String(V(i, 7) || ''), status: String(V(i, 8) || ''), sumber: String(V(i, 9) || '') }); }
    return out.length ? out : null;
  }
  const NAMA_JENIS_SF = { 'geser': 'Geser', 'geser (gelincir S)': 'Geser (gelincir S)', 'guling': 'Guling', '|e|': 'Eksentrisitas |e| (m)', 'σ maks (kPa)': 'Tegangan dasar σ (kPa)', 'lereng Bishop': 'Lereng (Bishop)', 'lereng baji': 'Lereng (baji)', 'piping': 'Piping', 'apung': 'Apung' };
  function tabelSFExcel(B, ket) {
    const URUT = ['geser', 'guling', '|e|', 'σ maks (kPa)', 'apung', 'lereng Bishop', 'lereng baji', 'piping'];
    B = B.map((r) => (r.jenis === 'geser (gelincir S)' ? Object.assign({}, r, { jenis: 'geser' }) : r)); // gelincir S (KP-02) dan FK_g sama sama faktor geser: satu kolom
    const jenis = []; for (const r of B) if (!jenis.includes(r.jenis)) jenis.push(r.jenis);
    jenis.sort((a, b) => (URUT.indexOf(a) + 99 * (URUT.indexOf(a) < 0)) - (URUT.indexOf(b) + 99 * (URUT.indexOf(b) < 0)));
    const grup = [], peta = new Map();
    for (const r of B) { const k = r.bagian + '|' + r.kondisi; let gr = peta.get(k); if (!gr) { gr = { bagian: r.bagian, kondisi: r.kondisi, sel: {} }; peta.set(k, gr); grup.push(gr); } gr.sel[r.jenis] = r; }
    const banyak = new Set(grup.map((x) => x.bagian)).size > 1; let nTidak = 0, lalu = null;
    let h = '<div class="tabel-geser"><table class="sf-ringkas"><tr>' + (banyak ? '<th>' + T('Bagian') + '</th>' : '') + '<th>' + T('Kondisi') + '</th>' + jenis.map((j) => '<th>' + esc(T(NAMA_JENIS_SF[j] || j)) + '</th>').join('') + '<th>' + T('Status Excel') + '</th></tr>';
    for (const gr of grup) {
      const aman = Object.values(gr.sel).every((r) => !/TIDAK/i.test(r.status)); if (!aman) nTidak++;
      h += '<tr>' + (banyak ? '<td>' + (gr.bagian !== lalu ? '<b>' + esc(T(gr.bagian)) + '</b>' : '') + '</td>' : '') + '<td>' + rumus(T(gr.kondisi)) + '</td>'; lalu = gr.bagian;
      for (const j of jenis) {
        const r = gr.sel[j]; if (!r || !isFinite(r.n)) { h += '<td class="kosong"></td>'; continue; }
        const ok = !/TIDAK/i.test(r.status), dp = /σ/.test(j) ? 0 : 2, ttl = ' title="' + esc(T('sel Excel') + ' ' + r.sumber) + '"';
        if (r.arah === '≥' && r.n >= 99) { h += /geser/.test(j) ? '<td class="kosong"' + ttl + '><b>–</b><span>' + T('tidak ada gaya geser') + '</span></td>' : '<td class="ok"' + ttl + '><b>&gt; 99</b><span>≥ ' + fmt(r.sy, 2) + '</span></td>'; continue; } // Excel menulis 99 bila tidak ada gaya pendorong
        h += '<td class="' + (ok ? 'ok' : 'tidak') + '"' + ttl + '><b>' + fmt(j === '|e|' ? Math.abs(r.n) : r.n, dp) + '</b><span>' + esc(r.arah) + ' ' + fmt(r.sy, dp) + '</span></td>';
      }
      h += '<td><span class="lencana ' + (aman ? 'aman' : 'awas') + '">' + T(aman ? 'AMAN' : 'TIDAK AMAN') + '</span></td></tr>';
    }
    h += '</table></div><p class="kecil">' + T(ket || 'Angka dari tabel SF ringkas Excel (lembar 16 langkah 10), yang merujuk sel asli tiap lembar analisis. Arahkan tetikus ke angka untuk melihat selnya. Hijau memenuhi syarat, merah tidak; sel kosong = cek itu tidak berlaku untuk kondisi tersebut.') + '</p>';
    return { h, n: grup.length, nTidak };
  }
  // bendungan urugan: stabilitas mercu pelimpah beton lima kondisi (lembar 25 blok K), baris dicari dari label, kolom dari kepala 'P1 kering' dst.
  function sfMercu25(b) {
    const g = window.WB[S25] || []; const i0 = g.findIndex((r) => r && typeof r[0] === 'string' && /^K\. Stabilitas mercu/.test(r[0])); if (i0 < 0) return null;
    const kep = g[i0 + 1] || []; const cari = (lab) => { for (let i = i0 + 2; i < i0 + 60 && i < g.length; i++) { const a = g[i] && g[i][0]; if (typeof a === 'string' && a.startsWith(lab)) return i + 1; } return 0; };
    const R = { g: cari('SF guling'), s: cari('SF geser'), min: cari('SF minimum'), e: cari('Eksentrisitas'), eb: cari('Batas eksentrisitas'), sig: cari('Tegangan dasar maksimum'), qa: cari('Daya dukung izin'), st: cari('Cek stabilitas mercu') };
    const out = [];
    kep.forEach((v, c) => { if (typeof v !== 'string' || !v.startsWith(b.kode25 + ' ')) return; const k = hurufKol(c), V = (r) => num(book.A(S25, k + r)); const kond = v.slice(b.kode25.length + 1); const stt = String(book.A(S25, k + R.st));
      const baris = (jenis, r, rs, arah) => out.push({ bagian: 'Mercu pelimpah ogee', kondisi: kond, jenis, n: V(r), sy: V(rs), arah, status: stt, sumber: S25 + '!' + k + r });
      baris('geser', R.s, R.min, '≥'); baris('guling', R.g, R.min, '≥'); baris('|e|', R.e, R.eb, '≤'); baris('σ maks (kPa)', R.sig, R.qa, '≤'); });
    return out.length ? out : null;
  }
  // bendungan urugan bercelah: stabilitas blok mercu utama dan blok celah per m lebar (Excel desain akhir lembar 03 langkah 3J), menggantikan lembar 25 blok K
  function sfMercu3J(b) {
    const S = '03_BENDUNGAN', g = window.WB[S] || [], nama = { L21: 'Latuppa', P1: 'P1', B021: 'Bendungan Battang' }[b.seriR]; if (!nama) return null;
    const A = (i) => String((g[i] || [])[0] || '').trim(), out = []; let info = null;
    g.forEach((row, i0) => {
      const m = new RegExp('^' + nama.replace('.', '\\.') + ': blok (mercu utama|celah)$').exec(A(i0)); if (!m || !row || row[2] !== 'kering') return;
      const bag = m[1] === 'celah' ? 'Blok mercu di celah' : 'Blok mercu utama';
      const cari = (lab) => { for (let i = i0 + 1; i < i0 + 40 && i < g.length; i++) { if (/: blok (mercu utama|celah)$/.test(A(i))) break; if (A(i).startsWith(lab)) return i + 1; } return 0; };
      const R = { g: cari('SF guling'), s: cari('SF geser'), min: cari('SF minimum'), e: cari('Eksentrisitas'), eb: cari('Batas eksentrisitas'), sig: cari('Tegangan dasar maksimum'), qa: cari('Daya dukung izin'), st: cari('Cek stabilitas blok mercu'), bw: cari('Lebar dasar blok mercu'), dk: cari('Kedalaman koperan') };
      if (!R.g || !R.s || !R.st) return;
      if (!info && R.bw) info = { bw: num(book.A(S, 'C' + R.bw)), dk: num(book.A(S, 'C' + R.dk)) };
      for (let c = 2; c < row.length; c++) { const kond = row[c]; if (typeof kond !== 'string' || /^Satuan/.test(kond)) break; const k = hurufKol(c), V = (r) => (r ? num(book.A(S, k + r)) : NaN), stt = String(book.A(S, k + R.st));
        const baris = (jenis, r, rs, arah) => out.push({ bagian: bag, kondisi: kond, jenis, n: V(r), sy: V(rs), arah, status: stt, sumber: S + '!' + k + r });
        baris('geser', R.s, R.min, '≥'); baris('guling', R.g, R.min, '≥'); baris('|e|', R.e, R.eb, '≤'); baris('σ maks (kPa)', R.sig, R.qa, '≤'); }
    });
    return out.length ? { baris: out, info } : null;
  }
  // floodway: faktor keamanan pipa, kolam masuk dan rumah PLTMH pada tujuh kondisi (Excel 09 langkah 9, tabel 'Hasil per kondisi')
  function isiStabFw() {
    const sh = '09_FLOODWAY', g = window.WB[sh] || []; const A = (i) => String((g[i] || [])[0] || '');
    const iH = g.findIndex((r) => r && r[0] === 'Uraian' && r[2] === 'Kering'); if (iH < 0) return false;
    let i1 = g.length; for (let i = iH + 1; i < g.length; i++) if (/^LANGKAH/.test(A(i))) { i1 = i; break; }
    const kol = []; for (let c = 2; c < (g[iH] || []).length; c++) { const v = g[iH][c]; if (typeof v !== 'string' || /^Satuan/.test(v)) break; kol.push(c); }
    const V = (i, c) => book.get(sh, i, c), cari = (re, dari) => { for (let i = dari || iH; i < i1; i++) if (re.test(A(i))) return i; return -1; };
    const c0 = (re) => { for (let i = 0; i < iH; i++) if (re.test(A(i))) return num(book.get(sh, i, 2)); return NaN; };
    const iSyG = cari(/^Syarat FK geser/), iSyA = cari(/^Syarat FK apung/), iEB = cari(/^Batas eksentrisitas/), iPq = cari(/^Pengali daya dukung/), iKat = cari(/^Kategori beban/), iKea = cari(/^Keadaan/);
    const iKolam = cari(/^Kolam masuk/), iRumah = cari(/^Rumah PLTMH/), Bk = c0(/^Lebar dasar fondasi/), Lh = c0(/^Panjang rumah PLTMH/), qaR = c0(/^Daya dukung izin pasir/);
    const iCekK = cari(/^Cek kolam masuk/); const mq = /'?01_DATA'?!\$?([A-Z]+)\$?(\d+)/.exec(String((g[iCekK] || [])[kol[0]] || '')); const qaK = mq ? num(book.A('01_DATA', mq[1] + mq[2])) : NaN;
    const grup = [
      [T('Pipa RCP D 2,5 m'), iH, [[/^FK apung pipa/, 'FK apung', 'apung'], [/^FK tekanan dalam/, 'FK tekanan dalam', 1], [/^FK retak/, 'FK retak 0,3 mm', 1], [/^Cek pipa/, 'Cek pipa', 'cek']]],
      [T('Kolam masuk'), iKolam, [[/^FK apung kolam/, 'FK apung', 'apung'], [/^FK geser kolam/, 'FK geser', 'geser'], [/^FK guling kolam/, 'FK guling', null], [/^Eksentrisitas/, 'Eksentrisitas |e|', ['e', Bk]], [/^Tegangan tanah terbesar/, 'Tegangan dasar σ (kPa)', ['q', qaK]], [/^Cek kolam masuk/, 'Cek kolam masuk', 'cek']]],
      [T('Rumah PLTMH'), iRumah, [[/^FK apung rumah/, 'FK apung', 'apung'], [/^FK geser rumah/, 'FK geser', 'geser'], [/^FK guling rumah/, 'FK guling', null], [/^Eksentrisitas/, 'Eksentrisitas e', ['e', Lh]], [/^Tegangan tanah terbesar/, 'Tegangan dasar σ (kPa)', ['q', qaR]], [/^Cek rumah PLTMH/, 'Cek rumah PLTMH', 'cek']]]];
    let h = '<div class="tabel-geser"><table class="sf-ringkas sf-fw"><tr><th>' + T('Bagian') + '</th>' + kol.map((c) => '<th title="' + esc(T(String(iKea >= 0 ? V(iKea, c) : ''))) + '">' + esc(T(String(g[iH][c]))) + (iKat >= 0 ? '<span class="kecil">' + esc(T(String(V(iKat, c)))) + '</span>' : '') + '</th>').join('') + '</tr>';
    let nTidak = 0; const kondTidak = new Set();
    for (const [nmG, i0, daftar] of grup) {
      if (i0 < 0) continue; h += '<tr class="grup"><td colspan="' + (kol.length + 1) + '">' + nmG + '</td></tr>';
      for (const [re, nm, sy] of daftar) {
        const i = cari(re, i0); if (i < 0) continue; h += '<tr><td>' + T(nm) + '</td>';
        for (const c of kol) {
          const v = V(i, c);
          if (sy === 'cek') { const aman = !/TIDAK/i.test(String(v)); if (!aman) { nTidak++; kondTidak.add(c); } h += '<td><span class="lencana ' + (aman ? 'aman' : 'awas') + '">' + esc(T(String(v))) + '</span></td>'; continue; }
          const x = num(typeof v === 'string' ? parseFloat(v) : v);
          if (!isFinite(x)) { h += '<td class="kosong"></td>'; continue; }
          if (sy !== null && typeof sy !== 'object' && x >= 99) { h += '<td class="kosong"><b>–</b><span>' + T('tidak ada gaya') + '</span></td>'; continue; }
          let lim = NaN, teks = '', ok = true;
          if (sy === 'apung' || sy === 'geser') { lim = num(V(sy === 'apung' ? iSyA : iSyG, c)); ok = !(x < lim); teks = '≥ ' + fmt(lim, 2); }
          else if (typeof sy === 'number') { lim = sy; ok = !(x < lim); teks = '≥ ' + fmt(lim, 2); }
          else if (sy && sy[0] === 'e') { const eb = num(V(iEB, c)); lim = eb * sy[1]; ok = !(Math.abs(x) > lim + 1e-9); teks = '≤ ' + fmt(lim, 2) + ' m'; }
          else if (sy && sy[0] === 'q') { const pq = num(typeof V(iPq, c) === 'string' ? parseFloat(V(iPq, c)) : V(iPq, c)); lim = (isFinite(pq) ? pq : 1) * sy[1]; ok = !(x > lim); teks = isFinite(lim) ? '≤ ' + fmt(lim, 0) : ''; }
          const tampil = sy && sy[0] === 'e' ? Math.abs(x) : x;
          h += '<td class="' + (sy === null ? '' : ok ? 'ok' : 'tidak') + '"><b>' + fmt(tampil, sy && sy[0] === 'q' ? 1 : 2) + '</b>' + (teks ? '<span>' + teks + '</span>' : sy === null ? '<span>' + T('informasi') + '</span>' : '') + '</td>';
        }
        h += '</tr>';
      }
    }
    h += '</table></div><p class="kecil">' + T('Semua angka dibaca dari Excel 09 langkah 9 (tabel hasil per kondisi). Syarat FK geser dan apung, batas eksentrisitas dan pengali daya dukung mengikuti kategori beban USACE EM 1110-2-2100 (biasa, tidak biasa, ekstrem). FK guling hanya informasi: kestabilan guling dicek lewat letak resultan (eksentrisitas). Tanda – berarti tidak ada gaya angkat atau gaya geser pada kondisi itu.') + '</p>';
    $('ringkasSF').innerHTML = h;
    $('stabRingkas').textContent = kondTidak.size ? TF('{0} dari {1} kondisi perlu tindakan', kondTidak.size, kol.length) : TF('semua {0} kondisi aman', kol.length);
    return true;
  }
  function isiStab() {
    const b = st.b; const kotak = $('kotakStab'); const fw = b.jenis === 'floodway';
    if (b.kolamBd) { kotak.hidden = true; return; } // kolam Bd: tanggul tanah tanpa tabel SF di Excel; stabilitas bendung Bd ada di halaman Bendung Bd
    const sub = document.querySelector('#kotakStab .sub'), ket = document.querySelector('#kotakStab > p.kecil');
    const asli = (n) => String(asliTeks.has(n) ? asliTeks.get(n) : n.nodeValue).trim(), nS = sub.firstChild, nK = ket.firstChild;
    nS.nodeValue = (fw ? T('Faktor keamanan floodway semua kondisi (lembar 09 langkah 9)') : T(asli(nS))) + ' ';
    nK.nodeValue = fw ? T('Pipa, kolam masuk dan rumah PLTMH dicek pada kondisi kering, normal, banjir Q2 sampai Q1000 dan gempa OBE. Angka hijau memenuhi syarat, merah tidak.') + (b.fwR && window.WB['02_KOLAM_INLET'] ? ' ' + T('Kolam inlet floodway dicek di Excel desain akhir lembar 02 langkah 2D (gaya angkat dan daya dukung), lihat kotak Desain akhir di bawah.') : '') : T(asli(nK));
    const ok = ['bendung', 'sabo', 'checkdam', 'bendungan'].includes(b.jenis), S = !fw && ok ? blokStab(b) : null, SFX = fw ? null : sfExcel(b), saja = !fw && !S && !!SFX; // saja: hanya tabel SF (kolam, bendungan kering, tanggul)
    if (saja) { nS.nodeValue = T('Faktor keamanan semua kondisi (Excel lembar 16 langkah 10)') + ' '; nK.nodeValue = T('Ringkasan faktor keamanan tiap bagian bangunan pada kondisi kering, normal, banjir, surut cepat dan gempa yang berlaku.'); }
    for (const id of ['kasusStab', 'kanvasStab', 'cekStab']) $(id).style.display = fw || saja ? 'none' : '';
    document.querySelector('#kotakStab .isiStab').style.display = fw || saja ? 'none' : '';
    if (fw) { kotak.hidden = !isiStabFw(); return; }
    if (b.seriKol) { const J = b.seriR ? sfMercu3J(b) : null, M = J ? J.baris : sfMercu25(b); kotak.hidden = !M; if (!M) return; for (const id of ['kasusStab', 'kanvasStab', 'cekStab']) $(id).style.display = 'none'; document.querySelector('#kotakStab .isiStab').style.display = 'none';
      nS.nodeValue = T('Stabilitas mercu pelimpah beton (lembar 25 blok K)') + ' '; nK.nodeValue = T('Mercu ogee beton per meter lebar (blok mercu 8 m, tumit hulu 3 m, koperan 2 m) dicek pada kondisi kering, muka air normal, banjir Q1000, PMF dan gempa OBE. Lereng timbunan dicek dengan Bishop di bawah.');
      if (!J && S25 !== '25_BENDUNGAN_50M') { const g = window.WB[S25] || [], r = (lab) => g.findIndex((x) => x && typeof x[0] === 'string' && x[0].startsWith(lab)) + 1, kk = hurufKol(((g[r('Uraian') - 1] || []).findIndex((v) => typeof v === 'string' && v.startsWith(b.kode25 + ' ')))); nS.nodeValue = T('Stabilitas mercu pelimpah beton (lembar 26 blok K)') + ' '; nK.nodeValue = TF('Mercu ogee beton per meter lebar (tinggi blok {0} m, lebar dasar blok {1} m, tumit hulu {2} m, koperan {3} m) dicek pada kondisi kering, muka air normal, banjir Q1000, PMF dan gempa OBE. Lereng timbunan dicek dengan Bishop di bawah.', fmt(num(book.A(S25, kk + r('Tinggi mercu dari dasar fondasi'))), 0), fmt(num(book.A(S25, kk + r('Lebar dasar blok mercu'))), 0), fmt(num(book.A(S25, kk + r('Panjang tumit hulu'))), 0), fmt(num(book.A(S25, kk + r('Kedalaman koperan'))), 0)); }
      if (J) { nS.nodeValue = T('Stabilitas blok mercu pelimpah bercelah (Excel desain akhir lembar 03 langkah 3J)') + ' '; nK.nodeValue = TF('Blok mercu utama dan blok mercu di celah per meter lebar (lebar dasar blok {0} m, tumit hulu 3 m, koperan {1} m) dicek pada kondisi kering, muka air normal, banjir Q1000, PMF dan gempa OBE. Lereng timbunan dicek dengan Bishop di bawah.', fmt(J.info ? J.info.bw : NaN, 0), fmt(J.info ? J.info.dk : NaN, 0)); }
      const t = tabelSFExcel(M, J ? 'Angka dari Excel desain akhir lembar 03 langkah 3J. Arahkan tetikus ke angka untuk melihat selnya. Tanda – berarti tidak ada gaya dorong pada kondisi itu (waduk kosong), jadi geser dan guling tidak menentukan.' : S25 !== '25_BENDUNGAN_50M' ? 'Angka dari lembar 26 blok K. Arahkan tetikus ke angka untuk melihat selnya. Tanda – berarti tidak ada gaya dorong pada kondisi itu (waduk kosong), jadi geser dan guling tidak menentukan.' : 'Angka dari lembar 25 blok K. Arahkan tetikus ke angka untuk melihat selnya. Tanda – berarti tidak ada gaya dorong pada kondisi itu (waduk kosong), jadi geser dan guling tidak menentukan.'); $('ringkasSF').innerHTML = t.h.replace(/<td class="ok"( title="[^"]*")><b>&gt; 99<\/b><span>[^<]*<\/span>/g, '<td class="kosong"$1><b>–</b><span>' + T('tidak ada gaya dorong') + '</span>');
      $('stabRingkas').textContent = t.nTidak ? TF('{0} dari {1} kondisi perlu tindakan', t.nTidak, t.n) : TF('semua {0} kondisi aman', t.n); return; }
    if (saja) { const t = tabelSFExcel(SFX); $('ringkasSF').innerHTML = t.h; $('stabRingkas').textContent = t.nTidak ? TF('{0} dari {1} kondisi perlu tindakan', t.nTidak, t.n) : TF('semua {0} kondisi aman', t.n); kotak.hidden = false; return; }
    kotak.hidden = !S; if (!S) return;
    st.kasusStab = st.kasusStab || {}; let k = st.kasusStab[b.id] || 0; if (k >= S.kasus.length) k = 0;
    $('kasusStab').innerHTML = S.kasus.map((c, i) => '<button class="kasus-tombol' + (i === k ? ' aktif' : '') + '" data-k="' + i + '">' + rumus(T(c.nama)) + '</button>').join('');
    $('kasusStab').querySelectorAll('button').forEach((bt) => bt.onclick = () => { st.kasusStab[b.id] = +bt.dataset.k; isiStab(); });
    const c = S.kasus[k]; const { Fs, Fo, xR, e, B, sig, qa, lab, FoMin, FsMin2 } = nilaiStab(S, c);
    const kartu = [];
    kartu.push([T('Geser'), Fs, FsMin2, Fs >= FsMin2, 'FS ≥ ' + fmt(FsMin2, 2)]);
    if (isFinite(Fo)) kartu.push([T('Guling'), Fo, FoMin, Fo >= FoMin, 'FK ≥ ' + fmt(FoMin, 2)]);
    const lengkap = isFinite(xR) && isFinite(e);
    if (lengkap) kartu.push([T('Eksentrisitas |e|'), Math.abs(e), B / 6, Math.abs(e) <= B / 6 + 1e-9, '≤ B/6 = ' + fmt(B / 6, 2) + ' m']);
    if (!lengkap) { /* hanya cek geser (mis. bendung gerak) */ } else if (isFinite(qa)) kartu.push([T('Tegangan dasar σ'), sig, qa, sig <= qa, '≤ q_a = ' + fmt(qa, 0) + ' kPa']);
    else kartu.push([T('Tegangan dasar σ'), sig, NaN, true, T('kPa, dibandingkan daya dukung fondasi')]);
    $('cekStab').innerHTML = kartu.map(([n, v, sy2, okk, t]) => '<div class="' + (okk ? 'ok' : 'tidak') + '">' + n + '<b>' + fmt(v, 2) + '</b><span>' + rumus(t) + '</span></div>').join('') +
      (c.status ? '<div class="' + (/TIDAK/.test(String(c.status.v)) ? 'tidak' : 'ok') + '">' + T('Status Excel') + '<b>' + rumus(T(String(c.status.v))) + '</b><span>' + rumus(T(lab.replace(/^Status\s*/, ''))) + '</span></div>' : '');
    const nTidak = S.kasus.filter((cc) => cc.status && /TIDAK/.test(String(cc.status.v))).length;
    $('stabRingkas').textContent = nTidak ? TF('{0} dari {1} kasus perlu tindakan', nTidak, S.kasus.length) : TF('semua {0} kasus aman', S.kasus.length);
    $('kanvasStab').style.display = lengkap ? '' : 'none'; if (lengkap) gambarStab(b, S, c, { Fs, Fo, xR, e, B });
    if (SFX) { const t = tabelSFExcel(SFX); $('ringkasSF').innerHTML = t.h; $('stabRingkas').textContent = t.nTidak ? TF('{0} dari {1} kondisi perlu tindakan', t.nTidak, t.n) : TF('semua {0} kondisi aman', t.n); } else $('ringkasSF').innerHTML = ringkasSF(b, S);
    // tabel
    let h = '<table class="t17">';
    for (const r of c.baris) { if (/^Status/.test(r.u)) continue; const v = r.v; const nil = typeof v === 'number' ? fmt(v) : rumus(T(String(v == null ? '' : v)));
      h += '<tr><td>' + rumus(T(r.u)) + (r.s ? ' <i>' + rumus(String(r.s)) + '</i>' : '') + (r.rum ? '<div class="rumus">' + rumus(T(String(r.rum))) + '</div>' : '') + (r.sum ? '<div class="sumber">' + rumus(T(String(r.sum))) + '</div>' : '') + '</td><td class="nilai">' + nil + '</td><td class="satuan">' + esc(r.sat || '') + '</td></tr>'; }
    document.querySelector('#kotakStab .isiStab').innerHTML = h + '</table>';
  }
  function panah(x, x1, y1, x2, y2, warna, teks, tebal, pos) {
    const L = Math.hypot(x2 - x1, y2 - y1); if (L < 2) return;
    x.strokeStyle = warna; x.fillStyle = warna; x.lineWidth = tebal || 2.5; x.beginPath(); x.moveTo(x1, y1); x.lineTo(x2, y2); x.stroke();
    const a = Math.atan2(y2 - y1, x2 - x1); x.beginPath(); x.moveTo(x2, y2); x.lineTo(x2 - 11 * Math.cos(a - 0.4), y2 - 11 * Math.sin(a - 0.4)); x.lineTo(x2 - 11 * Math.cos(a + 0.4), y2 - 11 * Math.sin(a + 0.4)); x.closePath(); x.fill();
    if (teks) { x.font = 'bold 12px Segoe UI, Arial'; x.lineWidth = 3; x.strokeStyle = 'rgba(255,255,255,.95)'; let tx = x1 + (x2 - x1) * 0.5 + (Math.abs(x2 - x1) > Math.abs(y2 - y1) ? 0 : 8), ty = y1 + (y2 - y1) * 0.5 - (Math.abs(x2 - x1) > Math.abs(y2 - y1) ? 8 : 0); if (pos === 'ekor') { tx = x1 + 8; ty = y1 + 10; } else if (pos === 'ujung') { tx = x2 + 10; ty = y2 - 10; } teksSub(x, teks, tx, ty, Math.abs(x2 - x1) > Math.abs(y2 - y1) ? 'center' : 'left', warna); }
  }
  // teks kanvas dengan subskrip: "P_w 78 kN" digambar P lalu w kecil di bawah
  function teksSub(x, teks, tx, ty, rata, warna) {
    const m = /^([^_\s]+)_([^\s]+)(.*)$/.exec(teks); const f0 = x.font; const fk = f0.replace(/(\d+)px/, (q, n) => Math.round(n * 0.75) + 'px');
    const bag = m ? [[m[1], f0, 0], [m[2], fk, 4], [m[3], f0, 0]] : [[teks, f0, 0]];
    let lebar = 0; for (const [t, f] of bag) { x.font = f; lebar += x.measureText(t).width; }
    let cx = rata === 'center' ? tx - lebar / 2 : rata === 'right' ? tx - lebar : tx; x.textAlign = 'left';
    for (const [t, f, dy] of bag) { x.font = f; x.strokeText(t, cx, ty + dy); x.fillStyle = warna; x.fillText(t, cx, ty + dy); cx += x.measureText(t).width; }
    x.font = f0;
  }
  function gambarStab(b, S, c, R) {
    const cv = $('kanvasStab'); const W = cv.clientWidth, H = cv.clientHeight; const pr = window.devicePixelRatio || 1;
    const x = siapKanvas(cv, W, H, pr);
    const G = (s) => num(c.sim[s] !== undefined ? c.sim[s] : S.param[s]); const ada = (s) => c.sim[s] !== undefined || S.param[s] !== undefined;
    const D = S.D; const Ht = isFinite(D('H_t')) ? D('H_t') : D('H'); const bt = isFinite(D('b_t')) ? D('b_t') : D('b');
    let mu, md; if (isFinite(D('m_u'))) { mu = D('m_u'); md = isFinite(D('m_d')) ? D('m_d') : D('m'); } else { mu = D('m'); md = D('n'); }
    let Bb = isFinite(D('B_b')) ? D('B_b') : D('B'); if (!isFinite(Bb)) Bb = R.B;
    const BT = R.B; const lantai = b.jenis === 'bendung' ? Math.max(0, BT - Bb) : 0; const tl = b.jenis === 'bendung' ? (D('t') || 1) : 0;
    const hu = G('h_u'), hd = ada('h_d') ? G('h_d') : 0;
    // skala
    const Lg0 = st.geo.L; const zb0 = Lg0.s[0][1]; const zMin = Math.min(...Lg0.s.map((p) => p[1]), ...Lg0.g.filter((p) => p[1] > -90).map((p) => p[1])) - zb0;
    const xmin = -Math.max(4, 0.35 * BT), xmax = BT + Math.max(4, 0.25 * BT), ymax = Math.max(Ht, hu, hd) * 1.08 + 1.2, ymin = Math.min(-Math.max(2, 0.18 * Ht), zMin - 0.8);
    const sc = Math.min((W - 40) / (xmax - xmin), (H - 64) / (ymax - ymin)); const ox = 20 - xmin * sc + ((W - 40) - (xmax - xmin) * sc) / 2, oy = H - 22 + ymin * sc - ((H - 64) - (ymax - ymin) * sc) / 2;
    const X = (v) => ox + v * sc, Y = (v) => oy - v * sc;
    // bentuk bangunan asli dari gambar (garis s dan g di 90_BANTU_GAMBAR), digeser agar tumit hulu di x = 0
    const Lg = st.geo.L, sl = Lg.s, gl = Lg.g; const zb = sl[0][1]; let xh = sl[0][0];
    for (let i = 0; i < sl.length - 1; i++) if (sl[i + 1][1] > sl[i][1] + 0.05 && Math.abs(sl[i][1] - zb) < 0.05) { xh = sl[i][0]; break; }
    const ga = (v) => v - xh;
    // air hulu dan hilir (bangunan digambar di atasnya)
    const zTop = Math.max(...sl.map((p) => p[1])); const pk = sl.filter((p) => Math.abs(p[1] - zTop) < 1e-6); const xk0 = ga(pk[0][0]), xk1 = ga(pk[pk.length - 1][0]);
    x.fillStyle = 'rgba(70,140,210,.45)'; const hk = zTop - zb;
    if (hu > hk + 0.05) { // banjir melimpas mercu: air hulu menyambung turun ke muka air hilir
      const xd = ga(Math.max(...sl.filter((p) => p[1] > zb + 0.5 * hk).map((p) => p[0]))) + 1;
      x.beginPath(); x.moveTo(0, Y(hu)); x.lineTo(X(xk0), Y(hu)); x.quadraticCurveTo(X(xk1), Y(hu), X(xd), Y(Math.max(hd, 0))); x.lineTo(X(xd), Y(0)); x.lineTo(0, Y(0)); x.closePath(); x.fill();
    } else x.fillRect(0, Y(hu), X(xk0 + (xk1 - xk0) * 0.5), hu * sc);
    if (hd > 0) x.fillRect(X(xk1), Y(hd), W - X(xk1), hd * sc);
    // air turun sampai ke lantai (kolam olak, galian); tanah hanya di bawah permukaan asli (garis s)
    const dalam = Math.min(0, ...sl.map((p) => p[1] - zb));
    x.fillRect(0, Y(0), X(xk0 + (xk1 - xk0) * 0.5), -dalam * sc); if (hd > 0) x.fillRect(X(xk1), Y(0), W - X(xk1), -dalam * sc);
    x.fillStyle = '#efe3c8'; x.beginPath(); x.moveTo(0, Y(sl[0][1] - zb));
    for (const [p, q] of sl) x.lineTo(X(ga(p)), Y(q - zb)); x.lineTo(W, Y(sl[sl.length - 1][1] - zb)); x.lineTo(W, H); x.lineTo(0, H); x.closePath(); x.fill();
    x.save(); x.beginPath(); x.rect(0, 0, W, H); x.clip();
    const poli = (atas, bawah) => { x.beginPath(); atas.forEach(([p, q], i) => (i ? x.lineTo(X(ga(p)), Y(q - zb)) : x.moveTo(X(ga(p)), Y(q - zb)))); [...bawah].reverse().forEach(([p, q]) => x.lineTo(X(ga(p)), Y(q - zb))); x.closePath(); };
    poli(sl, gl); x.fillStyle = b.jenis === 'sabo' || b.jenis === 'checkdam' ? '#b8a98f' : '#b9bec4'; x.fill(); x.strokeStyle = '#38424c'; x.lineWidth = 1.2; x.stroke();
    if (Lg.k) { poli(Lg.k, gl); x.fillStyle = '#b9bec4'; x.fill(); x.stroke(); }
    x.restore();
    // dasar dan sepertiga tengah
    x.fillStyle = 'rgba(255,214,0,.55)'; x.fillRect(X(BT / 3), Y(0), BT / 3 * sc, 6); x.strokeStyle = '#1d2733'; x.lineWidth = 2; x.beginPath(); x.moveTo(X(0), Y(0)); x.lineTo(X(BT), Y(0)); x.stroke();
    x.font = '11px Segoe UI, Arial'; x.fillStyle = '#5d4b00'; x.textAlign = 'center'; x.fillText(T('sepertiga tengah'), X(BT / 2), Y(0) + 18);
    // skala gaya
    const gaya = ['P_w', 'P_t', 'P_s', 'U', 'F_e', 'F_d', 'ΣV', 'ΣH'].map(G).filter(isFinite).map(Math.abs); const Fmax = Math.max(...gaya, 1); const L = (F) => 25 + 95 * Math.abs(F) / Fmax;
    const kN = (v) => fmt(v, 0) + ' kN';
    // berat
    const Mw = ada('M_W') ? G('M_W') : NaN; let Wsum = 0; for (const s in S.param) if (/^W\d*$/.test(s) || s === 'W_s') Wsum += num(S.param[s]) || 0;
    const xW = isFinite(Mw) && Wsum > 0 ? BT - Mw / Wsum : (ada('x_W') ? BT - G('x_W') : BT / 2);
    if (Wsum > 0) panah(x, X(xW), Y(Ht * 0.55) - L(Wsum) / 2, X(xW), Y(Ht * 0.55) + L(Wsum) / 2, '#55606b', 'W ' + kN(Wsum), 2.5, 'ekor');
    // gaya angkat
    const U = G('U'); if (isFinite(U) && U > 0) { const xU = ada('M_U') ? BT - G('M_U') / U : BT / 3; x.fillStyle = 'rgba(46,125,50,.18)'; x.beginPath(); x.moveTo(X(0), Y(0)); x.lineTo(X(0), Y(0) + 28); x.lineTo(X(BT), Y(0) + 10); x.lineTo(X(BT), Y(0)); x.closePath(); x.fill(); panah(x, X(xU), Y(0) + 26 + L(U) * 0.6, X(xU), Y(0) + 2, '#2e7d32', 'U ' + kN(U)); }
    // gaya air hulu
    const Pw = G('P_w'); if (isFinite(Pw) && Pw > 0) { const yw = ada('M_w') ? G('M_w') / Pw : hu / 3; panah(x, X(mu * yw) - L(Pw), Y(yw), X(mu * yw) - 2, Y(yw), '#1565c0', 'P_w ' + kN(Pw)); }
    const Ps = G('P_s'); if (isFinite(Ps) && Ps > 0) { const ys = (isFinite(D('h_sd')) ? D('h_sd') : Ht) / 3; panah(x, X(mu * ys) - L(Ps), Y(ys) + 14, X(mu * ys) - 2, Y(ys) + 14, '#8b5a2b', 'P_s ' + kN(Ps)); }
    const Pt = G('P_t'); if (isFinite(Pt) && Pt > 0) { const yt = hd / 3; panah(x, X(BT) + L(Pt) + 6, Y(yt), X(BT) + 6, Y(yt), '#1565c0', 'P_t ' + kN(Pt)); }
    const Fe = G('F_e'); if (isFinite(Fe) && Fe > 0) { const ye = ada('M_e') ? G('M_e') / Fe : Ht / 3; panah(x, X(Bb * 0.45) - L(Fe) / 2, Y(ye), X(Bb * 0.45) + L(Fe) / 2, Y(ye), '#ef6c00', 'F_e ' + kN(Fe)); }
    const Fd = G('F_d'); if (isFinite(Fd) && Fd > 0) { panah(x, X(mu * Ht * 0.9) - L(Fd), Y(Ht * 0.92), X(mu * Ht * 0.9) - 2, Y(Ht * 0.92), '#ef6c00', 'F_d ' + kN(Fd)); }
    // resultan
    const SV = G('ΣV'), SH = G('ΣH'); const xr = BT - R.xR; const Lr = L(Math.hypot(SV, SH)); const ang = Math.atan2(SV, SH);
    panah(x, X(xr) - Lr * Math.cos(ang), Y(0) - Lr * Math.sin(ang), X(xr), Y(0), '#c62828', 'R', 3.2, 'ujung');
    x.fillStyle = '#c62828'; x.beginPath(); x.arc(X(xr), Y(0), 4.5, 0, 2 * Math.PI); x.fill();
    // ukuran di bawah dasar
    x.font = '12px Segoe UI, Arial'; x.fillStyle = '#1d2733'; x.textAlign = 'left';
    x.fillText('ΣV = ' + kN(SV) + ',  ΣH = ' + kN(SH) + ',  xᵣ = ' + fmt(R.xR, 2) + ' m ' + T('dari kaki hilir') + ',  e = ' + fmt(R.e, 2) + ' m,  B = ' + fmt(BT, 2) + ' m', 12, 18);
    x.textAlign = 'left'; x.fillText('← ' + T('hulu'), 12, H - 8); x.textAlign = 'right'; x.fillText(T('hilir') + ' →', W - 12, H - 8);
  }

  // ---------- Bishop (13_BISHOP) ----------
  const BI = '13_BISHOP';
  const BISHOP_KOL = { TL: 'F', K1: 'G', BK11: ['C', 'D', 'E'], BK10: ['H', 'I', 'J'], TB: 'K', TT: 'L', K2: 'M', KB: 'N' }; // kolom 13_BISHOP (kepala baris 6)
  // konfigurasi Bishop: lembar 13 (baris tetap) atau lembar 25 blok I (urugan zonal, baris dicari dari label)
  const hurufKol = (c) => { let t = ''; c += 1; while (c) { const m = (c - 1) % 26; t = String.fromCharCode(65 + m) + t; c = Math.floor((c - 1) / 26); } return t; };
  function cfgBishop(b) {
    if (b.seriKol) {
      const g = window.WB[S25] || []; const i0 = g.findIndex((r) => r && typeof r[0] === 'string' && /^I\. Stabilitas lereng Bishop/.test(r[0])); if (i0 < 0) return null;
      const kep = g[i0 + 1] || []; const kols = []; kep.forEach((v, c) => { if (typeof v === 'string' && v.startsWith(b.kode25 + ':')) kols.push(hurufKol(c)); });
      const cari = (lab) => { for (let i = i0 + 2; i < i0 + 50 && i < g.length; i++) { const a = g[i] && g[i][0]; if (typeof a === 'string' && a.startsWith(lab)) return i + 1; } return 0; };
      const r = { nama: i0 + 2, H: cari('Tinggi lereng'), m: cari('Kemiringan lereng ditinjau'), w: cari('Lebar puncak'), m2: cari('Kemiringan lereng sisi lain'), yex: cari('Muka air luar'), xc: cari('Pusat lingkaran x'), yc: cari('Pusat lingkaran y'), R: cari('Jari jari'), b: cari('Lebar irisan'), FK: cari('Faktor keamanan'), FKm: cari('FK minimum') };
      return { S: S25, kols, r, tabel: [r.H, cari('m_α terkecil') || r.FKm + 2], kep: i0 + 1, reIr: /^I\d+\. Irisan/, ir: { x: 'B', ya: 'C', yd: 'D', yp: 'J', W: 'O', a: 'Q' }, catatan: i0 + 3, judul: S25 === '25_BENDUNGAN_50M' ? 'Stabilitas lereng metode Bishop, urugan zonal (lembar 25 blok I)' : 'Stabilitas lereng metode Bishop, urugan zonal (lembar 26 blok I)' };
    }
    const kols = [].concat(BISHOP_KOL[b.id] || []); if (!kols.length) return null;
    return { S: BI, kols, r: { nama: 6, H: 7, m: 8, w: 9, m2: 10, yex: 23, xc: 25, yc: 26, R: 27, b: 28, FK: 30, FKm: 31 }, tabel: [7, 33], kep: 5, reIr: /^B\d+\. Irisan/, ir: { x: 'B', ya: 'C', yd: 'D', yp: 'E', W: 'K', a: 'L' }, catatan: 2, judul: 'Stabilitas lereng metode Bishop (lembar 13)' };
  }
  function pasangBishop(b) { const u = (st.bish || {})[b.id]; if (!u) return; const C = cfgBishop(b); if (C) for (const a in u) book.setA(C.S, a, u[a]); }
  function isiBishop() {
    const b = st.b; const C = cfgBishop(b); const kols = C ? C.kols : []; $('kotakBishop').hidden = !kols.length; if (!kols.length) return;
    const SB = C.S, R0 = C.r; { const nS = document.querySelector('#kotakBishop .sub').firstChild; if (nS && nS.nodeType === 3) nS.nodeValue = T(C.judul) + ' '; }
    st.bishK = st.bishK || {}; const ki = Math.min(st.bishK[b.id] || 0, kols.length - 1); const kol = kols[ki];
    const N = (r) => num(book.A(SB, kol + r)); const nama = String(book.A(SB, kol + R0.nama));
    const kep = (window.WB[SB] || [])[C.kep] || [], kolHuruf = (c) => (c >= 0 ? hurufKol(c) : null), kSat = kolHuruf(kep.indexOf('Satuan')), kRum = kolHuruf(kep.indexOf('Rumus')); // kolom satuan dan rumus ikut jumlah kasus
    const kend = [[R0.m, 'Kemiringan lereng 1 : m', 0.25], [R0.xc, 'Pusat lingkaran x (m)', 0.5], [R0.yc, 'Pusat lingkaran y (m)', 0.5], [R0.R, 'Jari jari R (m)', 0.5]];
    $('kendaliBishop').innerHTML = (kols.length > 1 ? '<div class="kasus-bishop">' + kols.map((c, i) => '<button class="kasus-tombol' + (i === ki ? ' aktif' : '') + '" data-ki="' + i + '">' + esc(T(String(book.A(SB, c + R0.nama)).replace(/^[^:]+:\s*/, b.seriKol ? '' : '$&'))) + '</button>').join('') + '</div>' : '') + kend.map(([r, lab, stp]) => '<label>' + T(lab) + '<input type="number" step="' + stp + '" data-a="' + kol + r + '" value="' + (+N(r).toFixed(3)) + '"></label>').join('');
    $('kendaliBishop').querySelectorAll('button[data-ki]').forEach((el) => el.onclick = () => { st.bishK[b.id] = +el.dataset.ki; isiBishop(); });
    $('kendaliBishop').querySelectorAll('input').forEach((el) => el.onchange = () => { const v = parseFloat(el.value); if (!isFinite(v)) return; st.bish = st.bish || {}; st.bish[b.id] = st.bish[b.id] || {}; st.bish[b.id][el.dataset.a] = v; sibuk('Menghitung…', () => { pasang(b); isiBishop(); }); });
    const FK = N(R0.FK), FKm = N(R0.FKm); $('bishopRingkas').innerHTML = esc(T(nama)) + ': FK = <b style="color:' + (FK >= FKm ? '#2e7d32' : '#c62828') + '">' + fmt(FK, 3) + '</b> ' + (FK >= FKm ? '≥' : '<') + ' ' + fmt(FKm, 2);
    // irisan
    const g = window.WB[SB]; const it = g.findIndex((r) => r && typeof r[0] === 'string' && C.reIr.test(r[0]) && r[0].indexOf(nama) > 0);
    const K = C.ir; const ir = []; if (it >= 0) for (let r = it + 3; r <= it + 42; r++) { const v = (c) => num(book.A(SB, c + r)); ir.push({ i: r - it - 2, x: v(K.x), ya: v(K.ya), yd: v(K.yd), yp: v(K.yp), W: v(K.W), a: v(K.a) }); }
    // pembanding: lingkaran sepusat yang lebih dalam, FK dihitung rumus Excel yang sama (jari jari ditambah 0,12 / 0,25 / 0,4 H lalu dikembalikan)
    const alt = []; { const aR = kol + R0.R, Rv = N(R0.R), Hv = N(R0.H); if (isFinite(Rv) && isFinite(Hv) && Hv > 0) { for (const f of [0.12, 0.25, 0.4]) { book.setA(SB, aR, Rv + f * Hv); const fk = N(R0.FK); if (isFinite(fk) && fk > 0 && fk < 50) alt.push({ R: Rv + f * Hv, FK: fk }); } const u = (st.bish || {})[b.id], mA = /^([A-Z]+)(\d+)$/.exec(aR); let asli = Rv; if (u && aR in u) asli = u[aR]; else if (mA && book.rawAsli) { const c0 = [...mA[1]].reduce((t, ch) => t * 26 + ch.charCodeAt(0) - 64, 0) - 1, raw = book.rawAsli(SB, +mA[2] - 1, c0); if (raw !== undefined && raw !== null) asli = raw; } book.setA(SB, aR, asli); } } // kembalikan isi asli (rumus tetap rumus)
    gambarBishop(ir, { xc: N(R0.xc), yc: N(R0.yc), R: N(R0.R), b: N(R0.b), H: N(R0.H), m: N(R0.m), w: N(R0.w), m2: N(R0.m2), yex: N(R0.yex), FK, FKm, alt });
    let h = '<table class="t17">';
    for (let r = C.tabel[0]; r <= C.tabel[1]; r++) { const u = book.A(SB, 'A' + r); if (!u) continue; const v = book.A(SB, kol + r); const sym = book.A(SB, 'B' + r); const sat = kSat ? book.A(SB, kSat + r) : '', rum = kRum ? book.A(SB, kRum + r) : '';
      h += '<tr><td>' + rumus(T(String(u))) + (sym ? ' <i>' + rumus(String(sym)) + '</i>' : '') + (rum ? '<div class="rumus">' + rumus(T(String(rum))) + '</div>' : '') + '</td><td class="nilai">' + (typeof v === 'number' ? fmt(v) : esc(T(String(v == null ? '' : v)))) + '</td><td class="satuan">' + esc(sat || '') + '</td></tr>'; }
    document.querySelector('#kotakBishop .isiBishop').innerHTML = h + '</table><p class="kecil">' + rumus(T(String(book.A(SB, 'A' + C.catatan)))) + '</p>';
  }
  function gambarBishop(ir, P) { // tampilan diperbesar ke lereng yang ditinjau (kaki sampai puncak), bukan seluruh lingkaran
    const cv = $('kanvasBishop'); const W = cv.clientWidth, H = cv.clientHeight; const pr = window.devicePixelRatio || 1;
    const x = siapKanvas(cv, W, H, pr);
    const aktif = ir.filter((s) => s.ya > s.yd + 1e-6);
    const Lr = (isFinite(P.m) ? P.m : 3) * (isFinite(P.H) ? P.H : 10), wP = isFinite(P.w) ? P.w : 8; // lereng ditinjau dari kaki (x = 0) sampai tepi puncak
    let xa = -0.1 * Lr, xb = Lr + wP + 0.12 * Lr; if (aktif.length) { xa = Math.min(xa, aktif[0].x - P.b); xb = Math.max(xb, aktif[aktif.length - 1].x + P.b); }
    let ya = Math.min(0, ...aktif.map((s) => s.yd)), yb = (isFinite(P.H) ? P.H : Math.max(...ir.map((s) => s.ya))) + 0.06 * Lr;
    for (const a of P.alt || []) { const yl = P.yc - a.R; ya = Math.min(ya, Math.max(yl - 0.02 * P.H, -0.8 * P.H)); } // lingkaran pembanding ikut terlihat dengan label FK-nya
    ya -= 0.04 * (yb - ya) + 1;
    const pl = 16, prr = 16, pt = 70, pb = 22; // ruang atas untuk keterangan
    const sc = Math.min((W - pl - prr) / (xb - xa), (H - pt - pb) / (yb - ya)); const ox = pl - xa * sc + ((W - pl - prr) - (xb - xa) * sc) / 2, oy = H - pb + ya * sc;
    if (!(sc > 0) || !isFinite(sc)) return; // kanvas belum tampil (lebar 0): digambar ulang saat dibuka
    const X = (v) => ox + v * sc, Y = (v) => oy - v * sc, xL = (px) => (px - ox) / sc;
    const x0 = xL(0) - 5, x1 = xL(W) + 5, y0 = (oy - H) / sc - 5;
    // tanah: profil muka dari irisan, diperpanjang
    const prof = ir.map((s) => [s.x, s.ya]); const yKiri = prof[0][1], yKanan = prof[prof.length - 1][1];
    const tanah = () => { x.beginPath(); x.moveTo(X(Math.min(x0, prof[0][0])), Y(y0)); x.lineTo(X(Math.min(x0, prof[0][0])), Y(yKiri)); prof.forEach(([p, q]) => x.lineTo(X(p), Y(q))); x.lineTo(X(Math.max(x1, prof[prof.length - 1][0])), Y(yKanan)); x.lineTo(X(Math.max(x1, prof[prof.length - 1][0])), Y(y0)); x.closePath(); };
    if (P.yex > 0) { x.fillStyle = 'rgba(70,140,210,.35)'; const xw = (() => { for (const [p, q] of prof) if (q >= P.yex) return p; return prof[0][0]; })(); x.fillRect(X(x0), Y(P.yex), X(xw) - X(x0), (P.yex - y0) * sc); } // air luar dulu, lalu tanah menutupinya
    tanah(); x.fillStyle = '#efe3c8'; x.fill(); x.strokeStyle = '#6d4c41'; x.lineWidth = 1.5; x.stroke();
    // lingkaran pembanding yang lebih dalam (abu abu, hanya bagian di dalam tubuh)
    const alt = (P.alt || []).filter((a) => isFinite(a.FK));
    if (alt.length) { x.save(); tanah(); x.clip(); x.setLineDash([6, 5]); x.strokeStyle = 'rgba(70,80,90,.75)'; x.lineWidth = 1.6;
      for (const a of alt) { x.beginPath(); x.arc(X(P.xc), Y(P.yc), a.R * sc, 0, 2 * Math.PI); x.stroke(); }
      x.restore(); x.setLineDash([]);
      x.font = '600 11px Segoe UI, Arial'; x.textAlign = 'center';
      for (const a of alt) { const xl = Math.max(xL(60), Math.min(xL(W - 60), P.xc)), yl = P.yc - Math.sqrt(Math.max(0, a.R * a.R - (xl - P.xc) * (xl - P.xc))); const t = 'FK ' + fmt(a.FK, 2);
        x.lineJoin = 'round'; x.lineWidth = 3; x.strokeStyle = 'rgba(255,255,255,.9)'; x.strokeText(t, X(xl), Y(yl) - 5); x.fillStyle = '#37424d'; x.fillText(t, X(xl), Y(yl) - 5); } }
    // irisan bidang longsor kritis
    const lbr = P.b * sc, tiap = lbr >= 18 ? 1 : lbr >= 9 ? 2 : 5;
    for (const s of aktif) { const xa2 = X(s.x - P.b / 2), xb2 = X(s.x + P.b / 2); const yj = Math.min(Math.max(s.yp, s.yd), s.ya);
      x.fillStyle = 'rgba(160,120,70,.6)'; x.fillRect(xa2, Y(s.ya), xb2 - xa2, (s.ya - yj) * sc); x.fillStyle = 'rgba(30,110,190,.45)'; x.fillRect(xa2, Y(yj), xb2 - xa2, (yj - s.yd) * sc);
      x.strokeStyle = 'rgba(60,40,20,.75)'; x.lineWidth = 1; x.strokeRect(xa2, Y(s.ya), xb2 - xa2, (s.ya - s.yd) * sc);
      if (s.i % tiap === 0) { x.font = '600 11px Segoe UI, Arial'; x.textAlign = 'center'; x.lineJoin = 'round'; x.lineWidth = 3; x.strokeStyle = 'rgba(255,255,255,.9)'; x.strokeText(String(s.i), (xa2 + xb2) / 2, Y(s.ya) - 5); x.fillStyle = '#1d2733'; x.fillText(String(s.i), (xa2 + xb2) / 2, Y(s.ya) - 5); } }
    // garis piezometrik
    x.strokeStyle = '#1565c0'; x.lineWidth = 1.5; x.setLineDash([6, 4]); x.beginPath(); { let ada = false; ir.forEach((s) => { if (!(s.yp > -100)) { ada = false; return; } if (ada) x.lineTo(X(s.x), Y(s.yp)); else x.moveTo(X(s.x), Y(s.yp)); ada = true; }); } x.stroke(); x.setLineDash([]);
    // lingkaran kritis
    x.strokeStyle = '#c62828'; x.lineWidth = 2.2; x.beginPath(); x.arc(X(P.xc), Y(P.yc), Math.max(0, P.R * sc), 0, 2 * Math.PI); x.stroke();
    const sKanan = aktif[aktif.length - 1] || ir[ir.length - 1], sKiri = aktif[0] || ir[0];
    const dlm = aktif.length ? Math.max(...aktif.map((s) => s.ya - s.yd)) : 0;
    const Odalam = Y(P.yc) > pt - 6 && Y(P.yc) < H && X(P.xc) > 0 && X(P.xc) < W; // pusat terlihat?
    x.setLineDash([4, 4]); x.strokeStyle = '#c62828'; x.lineWidth = 1.2; x.beginPath(); x.moveTo(X(sKanan.x), Y(sKanan.yd));
    if (Odalam) x.lineTo(X(P.xc), Y(P.yc)); else { const dx = P.xc - sKanan.x, dy = P.yc - sKanan.yd, k = Math.max(0, (Y(sKanan.yd) - (pt - 4)) / (dy * sc)); x.lineTo(X(sKanan.x + dx * k), Y(sKanan.yd + dy * k)); } x.stroke(); x.setLineDash([]);
    x.fillStyle = '#c62828'; x.font = 'bold 12px Segoe UI, Arial'; x.textAlign = 'right';
    const tO = 'O (' + fmt(P.xc, 2) + '; ' + fmt(P.yc, 2) + '), R = ' + fmt(P.R, 2) + ' m' + (Odalam ? '' : ' ' + T('(pusat di atas gambar)'));
    x.lineJoin = 'round'; x.lineWidth = 4; x.strokeStyle = 'rgba(255,255,255,.95)';
    if (Odalam) { x.beginPath(); x.arc(X(P.xc), Y(P.yc), 4, 0, 2 * Math.PI); x.fill(); x.textAlign = 'left'; x.strokeText(tO, X(P.xc) + 8, Y(P.yc) - 6); x.fillText(tO, X(P.xc) + 8, Y(P.yc) - 6); } else { x.strokeText(tO, W - 14, 22); x.fillText(tO, W - 14, 22); }
    // keterangan
    x.textAlign = 'left'; x.font = 'bold 14px Segoe UI, Arial'; x.fillStyle = P.FK >= P.FKm ? '#2e7d32' : '#c62828'; x.fillText('FK = ' + fmt(P.FK, 3) + (P.FK >= P.FKm ? ' ≥ ' : ' < ') + fmt(P.FKm, 2) + ' (' + T(P.FK >= P.FKm ? 'AMAN' : 'TIDAK AMAN') + ')', 14, 22);
    x.font = '12px Segoe UI, Arial'; x.fillStyle = '#1565c0'; x.fillText(T('garis putus biru = garis piezometrik (muka air dalam tanah)'), 14, 40); x.fillStyle = '#5d4037'; x.fillText(T('irisan: cokelat = tanah kering, biru = tanah jenuh air (di bawah garis piezometrik), bukan air bebas'), 14, 56);
    const lebih = alt.length && alt.every((a) => a.FK > P.FK);
    $('bishopCatatan').textContent = aktif.length ? TF(dlm < 0.15 * P.H ? 'Bidang longsor kritis (merah) adalah longsoran dangkal di muka lereng: lebar {0} m, tebal paling besar {1} m, {2} irisan.' : 'Bidang longsor kritis (merah): lebar {0} m, tebal paling besar {1} m, {2} irisan.', fmt(sKanan.x - sKiri.x + P.b, 1), fmt(dlm, 2), aktif.length) + (alt.length ? ' ' + (lebih ? TF('Lingkaran sepusat yang lebih dalam (abu abu putus putus, dihitung dengan rumus Excel yang sama) memberi FK {0}, lebih besar, jadi longsoran dalam lebih aman.', alt.map((a) => fmt(a.FK, 2)).join('; ')) : TF('Lingkaran sepusat yang lebih dalam (abu abu putus putus) memberi FK {0}.', alt.map((a) => fmt(a.FK, 2)).join('; '))) : '') : '';
  }
  // ---------- Detail bangunan kolam (lembar 18) ----------
  const S18 = '18_DETAIL_KOLAM'; const KOL18 = { K1: 3, K2: 4, KB: 5 };
  const GAMBAR18 = { K1: [['lembar_01.png', 'Denah dan potongan bendung keluar Kolam 1']], K2: [['lembar_02.png', 'Pelimpah samping Kolam 2']], KB: [['lembar_03.png', 'Bendung tetap keluar Kolam Battang']] };
  function sel18(r, c) { const v = book.get(S18, r - 1, c - 1); return XL.isErr(v) ? '' : v; }
  function teks18(r, c) { const g = window.WB[S18] && window.WB[S18][r - 1]; const v = g ? g[c - 1] : null; const t = v == null ? '' : (typeof v === 'string' && v[0] === '=' ? sel18(r, c) : v); return typeof t === 'string' ? T(t) : t; }
  function selL(S, r, c) { const v = book.get(S, r - 1, c - 1); return XL.isErr(v) ? '' : v; }
  function teksL(S, r, c) { const g = window.WB[S] && window.WB[S][r - 1]; const v = g ? g[c - 1] : null; const t = v == null ? '' : (typeof v === 'string' && v[0] === '=' ? selL(S, r, c) : v); return typeof t === 'string' ? T(t) : t; }
  // tabel langkah dari lembar Excel: pilih(nomorLangkah, kepala) memberi nomor kolom nilai atau 0 (blok dilewati)
  const baris25 = {}; // nomor baris lembar 25 menurut awal label kolom A (blok A sampai H)
  function n25(b, lab) { const kc = S25 + '|' + lab; if (!(kc in baris25)) { const g = window.WB[S25] || [], cari = (l) => g.findIndex((r) => r && typeof r[0] === 'string' && r[0].startsWith(l)) + 1; baris25[kc] = cari(lab) || (ALIAS25[lab] ? cari(ALIAS25[lab]) : 0); } const r = baris25[kc]; return r > 0 ? num(book.A(S25, b.kol + r)) : NaN; }
  function tabelLangkah(S, pilih) {
    const n = window.WB[S].length; let h = '', buka = false, aman = 0, total = 0, col = 0, kep = {}, pertama = true, nL = 0;
    const tutup = () => { if (buka) h += '</table></details>'; buka = false; };
    for (let r = 1; r <= n; r++) {
      const A = String(teksL(S, r, 1)); const mB = /^2[56]_BENDUNGAN/.test(S) ? /^([A-L])\. \S/.exec(A) : null;
      if (/^LANGKAH \d+/.test(A) || mB) {
        tutup(); nL = mB ? mB[1] : +/^LANGKAH (\d+)/.exec(A)[1]; const hk = []; for (let c = 1; c <= 40; c++) hk.push(String(window.WB[S][r] && window.WB[S][r][c - 1] != null ? window.WB[S][r][c - 1] : ''));
        kep = {}; hk.forEach((t, i) => { if (t && !kep[t]) kep[t] = i + 1; }); col = /\)\. *(Volume dan biaya|Biaya)/i.test(A) ? 0 : pilih(nL, kep); // langkah biaya tidak ditampilkan
        if (!col) continue; const [jd, tj] = A.split('▸ Tujuan:');
        h += '<details' + (pertama ? ' open' : '') + '><summary><b>' + rumus(jd.trim()) + '</b>' + (tj ? '<span class="kecil"> Tujuan: ' + rumus(tj.trim()) + '</span>' : '') + '</summary><table class="t17">'; buka = true; pertama = false; continue;
      }
      if (!buka || A === '' || A === 'Uraian') continue;
      if (/biaya|harga/i.test(A)) continue; // biaya tidak ditampilkan di web
      const B = teksL(S, r, 2), v0 = selL(S, r, col); const v = v0 === null || v0 === undefined ? '' : v0;
      const sat = kep['Satuan'] ? teksL(S, r, kep['Satuan']) : '', rum = kep['Rumus'] ? teksL(S, r, kep['Rumus']) : '', sum = st.sumberR && st.sumberR.S === S && st.sumberR.r[r] ? T(st.sumberR.r[r]) : kep['Sumber atau acuan'] ? teksL(S, r, kep['Sumber atau acuan']) : ''; // baris yang ditimpa Excel revisi menyebut sumbernya
      if (v === '' && B) { h += '<tr><td>' + rumus(A) + ' <i>' + rumus(B) + '</i></td><td class="nilai kecil">' + T('tidak berlaku') + '</td><td></td></tr>'; continue; }
      if (v === '' && !B) { h += '<tr class="subjudul"><td colspan="3">' + rumus(A) + '</td></tr>'; continue; }
      const nil = typeof v === 'number' ? fmt(v, v !== 0 && Math.abs(v) < 0.1 ? 4 : undefined) : /^(AMAN|OK)$/.test(v) ? '<span class="lencana ok">' + T(v) + '</span>' : /^(TIDAK AMAN|belum)/.test(v) ? '<span class="lencana tidak">' + T(v) + '</span>' : rumus(T(String(v)));
      if (/^(AMAN|OK)(\b|$)/.test(v) && !/^TIDAK/.test(v)) aman++; if (/^(AMAN|OK|TIDAK AMAN|TIDAK OK|belum)/.test(v)) total++; // 'OK: kosong 19,8 jam ...' juga lolos
      h += '<tr><td>' + rumus(A) + (B ? ' <i>' + rumus(B) + '</i>' : '') + (rum ? '<div class="rumus">' + rumus(rum) + '</div>' : '') + (sum ? '<div class="sumber">' + rumus(sum) + '</div>' : '') + '</td><td class="nilai' + (typeof v === 'string' && v.length > 24 ? ' teks' : '') + '">' + nil + '</td><td class="satuan">' + rumus(sat || '') + '</td></tr>';
    }
    tutup(); return { h, aman, total };
  }
  function isiKolam() {
    const c = KOL18[st.b.id]; const box = $('kotakKolam'); box.hidden = !c || !window.WB[S18]; if (box.hidden) return;
    const R = tabelLangkah(S18, () => c); let h = R.h;
    const gb = (GAMBAR18[st.b.id] || []).concat([['lembar_04.png', 'Tanggul kolam, ruas pelimpah darurat dan pipa pembuang']]);
    h += '<details><summary><b>' + T('Gambar kerja') + '</b></summary>' + gb.map(([f, t]) => '<figure class="gambar18"><a href="img/kolam/' + f + '" target="_blank"><img src="img/kolam/' + f + '" alt="' + T(t) + '"></a><figcaption class="kecil">' + T(t) + '</figcaption></figure>').join('') + '</details>';
    box.querySelector('.isi18').innerHTML = h;
    $('kolamRingkas').textContent = R.total ? TF('{0} dari {1} cek aman', R.aman, R.total) : '';
  }
  // ---------- Sumur resapan (04 LANGKAH 4 dan 7) ----------
  // ---------- Floodway L shape: dua panel gambar Excel (melintang dan bangunan terjun), digambar statis ----------
  // floodway pipa RCP: potongan melintang pipa di bawah permukiman (panel kedua 09 di lembar 90)
  const PANEL_FWL = ['09_FLOODWAY: POTONGAN MELINTANG PIPA'];
  function isiFwL() {
    const ya = st.b.jenis === 'floodway'; const box = $('kotakFwL'); box.hidden = !ya; if (!ya) return;
    $('kanvasFwL2').hidden = true; $('fwLJudul2').hidden = true;
    PANEL_FWL.forEach((judul, i) => {
      const geo = bacaGeo(st.b, judul); const kv = $('kanvasFwL' + (i + 1)); const jd = $('fwLJudul' + (i + 1));
      if (!geo) { jd.textContent = T('Panel belum ada di Excel'); return; }
      const row = window.WB[G].find((r) => r && typeof r[0] === 'string' && r[0].startsWith(judul)); jd.textContent = T(String(row[0]).replace(/^09_FLOODWAY:\s*/, ''));
      // urutan pita sama dengan grafik bertumpuk Excel: tanah di bawah g, dinding pipa g..s, air s..w, dinding pipa w..a, urugan a..t
      kv.style.height = '360px'; gambarStatis(kv, geo.L, [['tanah', 'g', null], ['beton', 's', 'g'], ['air', 'w', 's'], ['beton', 'a', 'w'], ['urug', 't', 'a']], [], geo.ukr, true); // skala sama agar pipa tampak bulat
    });
  }
  function gambarStatis(kv, L, lapis, garisPutus, ukr, samaSkala) {
    const W = kv.clientWidth || 800, H = kv.clientHeight || 300, dpr = window.devicePixelRatio || 1; kv.width = W * dpr; kv.height = H * dpr;
    const c2 = kv.getContext('2d'); c2.setTransform(dpr, 0, 0, dpr, 0, 0); c2.clearRect(0, 0, W, H);
    let x0 = Infinity, x1 = -Infinity, z0 = Infinity, z1 = -Infinity;
    for (const k in L) for (const [x, z] of L[k]) { if (z <= -90) continue; x0 = Math.min(x0, x); x1 = Math.max(x1, x); z0 = Math.min(z0, z); z1 = Math.max(z1, z); }
    if (samaSkala && ukr) for (const u of ukr) if (u.arah === 't') z1 = Math.max(z1, u.z1 + 0.4); // label teks Excel (mis. rumah panggung) ikut masuk bidang gambar
    const dz = Math.max(0.5, z1 - z0); z0 -= 0.15 * dz; z1 += 0.12 * dz;
    const pad = { l: 46, r: 14, t: 12, b: 26 }; let sx = (W - pad.l - pad.r) / (x1 - x0), sz = (H - pad.t - pad.b) / (z1 - z0);
    const s0 = Math.min(sx, sz); if (sz > sx * 1) { sz = s0 * 1; } // skala tegak tidak lebih kecil dari mendatar
    if (samaSkala) { sx = sz = s0; const lebar = (x1 - x0) * s0, sisa = W - pad.l - pad.r - lebar; if (sisa > 0) { x0 -= sisa / 2 / s0; x1 += sisa / 2 / s0; } }
    const v = { x0, x1, z0, z1, W, H, pad, sx, sz, X: (x) => pad.l + (x - x0) * sx, Z: (z) => H - pad.b - (z - z0) * sz };
    const simpanCtx = ctx, simpanView = view, simpanLabel = labelAdegan; ctx = c2; view = v; labelAdegan = [];
    try {
      for (const [gaya, a, bw] of lapis) if (L[a]) pita(L[a], bw && L[bw] ? L[bw] : null, gaya);
      if (L.dL) teks(T('puncak dinding'), L.dL[0][0] + 0.3, L.dL[0][1] + 0.12, '#c62828', 'left', 11);
      for (const a of garisPutus) if (L[a]) garis(L[a], '#c62828', 1.4, [5, 4]);
      if (L.w && !samaSkala) garis(L.w, '#0b4f8a', 1.6); // pada pipa garis w adalah dinding dalam, bukan muka air
      if (L.h) { garis(L.h, '#ffffff', 5); garis(L.h, '#0b4f8a', 2.6); teks(T('suling suling'), L.h.find((p) => p[1] > -90)[0], L.h.find((p) => p[1] > -90)[1] + 0.25, '#0b4f8a', 'left', 11); }
      c2.fillStyle = '#5b6670'; c2.font = '11px Segoe UI, Arial'; c2.textAlign = 'right';
      const lk = niceStep((z1 - z0) / 4); for (let z = Math.ceil(z0 / lk) * lk; z <= z1; z += lk) c2.fillText(fmt(z, lk < 1 ? 1 : 0), pad.l - 6, v.Z(z) + 4);
      c2.textAlign = 'left'; c2.fillText(T('elevasi (m)'), 4, 12);
      if (ukr && ukr.length) gambarUkuranExcel(ukr, null);
    } finally { ctx = simpanCtx; view = simpanView; labelAdegan = simpanLabel; }
  }
  // daftar lompat ke kotak analisis yang tampil untuk bangunan ini
  function isiLompat() {
    const nav = $('lompat'); const ids = ['kotakRevisi', 'kotakTanggulG', 'kotakFem', 'kotakTambahan', 'kotakDrain', 'kotakSumur', 'kotakKondisiTabel', 'kotakKolam', 'kotakFwL', 'kotakJaring', 'kotakStab', 'kotakBishop'];
    const P = { kotakRevisi: 'Desain akhir dan reduksi debit', kotakTanggulG: 'Tanggul', kotakFem: 'FEM tumbukan batu', kotakTambahan: 'Analisis tambahan', kotakDrain: 'Drainase, parit halang dan koperan', kotakSumur: 'Sumur resapan', kotakKondisiTabel: 'Baru dibanding penuh endapan', kotakKolam: 'Detail bangunan kolam', kotakFwL: 'Potongan pipa floodway', kotakJaring: 'Jaring alir', kotakStab: 'Stabilitas', kotakBishop: 'Stabilitas lereng' };
    { let i = ids.indexOf('kotakDrain'); for (const c of LAIN) if (!ids.includes(c.id)) { ids.splice(++i, 0, c.id); P[c.id] = c.lompat; } }
    const ada = ids.filter((i) => $(i) && !$(i).hidden);
    nav.innerHTML = ada.length ? '<b>' + T('Lompat ke analisis:') + '</b>' + ada.map((i) => '<a href="#' + i + '">' + T(P[i]) + '</a>').join('') : '';
  }
  const GAMBAR_SUMUR = [['lembar_01.png', 'Denah tata letak di bantaran dan denah sumur (lembar 1/3)'], ['lembar_02.png', 'Potongan A-A dan B-B: dinding batako porus, geotekstil, 3 lubang bor (lembar 2/3)'], ['lembar_03.png', 'Detail tutup, kepala lubang bor dan perhitungan (lembar 3/3)']];
  function isiSumur() {
    const ya = st.b.jenis === 'checkdam'; const box = $('kotakSumur'); box.hidden = !ya; if (!ya) return;
    const R = tabelLangkah('04_CHECKDAM', (n, kep) => kep['Per sumur'] || 0); // blok sumur dikenali dari kepala kolom 'Per sumur' (kini hanya langkah 4)
    box.querySelector('.isiSumur').innerHTML = R.h + '<details><summary><b>' + T('Gambar kerja sumur resapan 2 × 2 × 2 m kosong tanpa kerikil, 3 lubang bor 6 m dan bak kontrol') + '</b></summary>' + GAMBAR_SUMUR.map(([f, t]) => '<figure class="gambar18"><a href="img/sumur/' + f + '" target="_blank"><img src="img/sumur/' + f + '" alt="' + T(t) + '"></a><figcaption class="kecil">' + T(t) + '</figcaption></figure>').join('') + '</details>';
    $('sumurRingkas').textContent = R.total ? TF('{0} dari {1} cek aman', R.aman, R.total) : '';
    siapSumur();
  }
  // ---------- Sumur resapan: animasi muka air saat menerima air dan meresap (Excel 04 langkah 4, Tabel D1) ----------
  const sm = { main: false, t: 0, raf: 0, d: null, p: null, tikus: null, tmaks: 24, waktuLalu: 0 };
  const angka = (x) => (typeof x === 'number' ? x : typeof x === 'string' && x.trim() !== '' && isFinite(+x) ? +x : NaN);
  function dataSumur() {
    const sh = '04_CHECKDAM', g = window.WB[sh] || []; let rH = -1, cT = -1;
    for (let r = 0; r < g.length && rH < 0; r++) { const row = g[r] || []; for (let c = 0; c < row.length; c++) if (row[c] === 't (jam)' && /^Q masuk/.test(String(row[c + 1] || ''))) { rH = r; cT = c; break; } }
    if (rH < 0) return null;
    const kep = g[rH], ci = (re) => { for (let c = cT; c < cT + 12; c++) if (re.test(String(kep[c] || ''))) return c; return -1; };
    const kol = { Q: cT + 1, h: ci(/^tinggi air/), R: ci(/^laju resap/), V: ci(/^volume/), L: ci(/^limpas/) }; const d = { t: [], Q: [], h: [], R: [], V: [], L: [] };
    for (let r = rH + 1; r < g.length; r++) { const t = angka(book.get(sh, r, cT)); if (!isFinite(t)) break; d.t.push(t);
      for (const k in kol) { const x = kol[k] >= 0 ? angka(book.get(sh, r, kol[k])) : NaN; d[k].push(isFinite(x) ? x : 0); } }
    // parameter dari blok langkah 4 (simbol kolom B, nilai kolom 'Per sumur')
    let i0 = -1, i1 = g.length; for (let r = 0; r < g.length; r++) { const a = String((g[r] || [])[0] || ''); if (i0 < 0 && /^LANGKAH 4/.test(a)) i0 = r; else if (i0 >= 0 && /^LANGKAH/.test(a)) { i1 = r; break; } }
    const p = {}; let cek = '';
    for (let r = Math.max(0, i0); r < i1; r++) { const row = g[r] || []; const sym = row[1]; if (typeof sym === 'string' && sym && p[sym] === undefined) p[sym] = angka(book.get(sh, r, 2)); if (/^Cek waktu kosong/.test(String(row[0] || ''))) cek = String(book.get(sh, r, 2) || ''); }
    let tKosong = isFinite(p.T) && isFinite(p.t_r) ? p.t_r + p.T : NaN; if (!isFinite(tKosong)) for (let i = 1; i < d.t.length; i++) if (d.h[i] <= 1e-6 && d.h[i - 1] > 1e-6 && d.t[i] > (p.t_r || 0)) { tKosong = d.t[i]; break; }
    return { d, p, cek, tKosong };
  }
  function siapSumur() {
    const D = dataSumur(); sm.d = D; if (!D || !D.d.t.length) { $('kanvasSumur').style.display = 'none'; return; }
    const tAkhir = D.d.t[D.d.t.length - 1]; sm.tmaks = Math.min(tAkhir, isFinite(D.tKosong) ? Math.ceil((D.tKosong + 3) / 2) * 2 : tAkhir);
    const sl = $('sumurWaktu'); sl.max = sm.tmaks; if (sm.t > sm.tmaks) sm.t = 0; sl.value = sm.t;
    sl.oninput = () => { sm.t = +sl.value; if (sm.main) putarSumur(false); gambarSumur(); };
    $('sumurPutar').onclick = () => putarSumur(!sm.main);
    $('sumurLaju').value = String(sm.laju || 1); $('sumurLaju').onchange = (e) => { sm.laju = +e.target.value; };
    $('sumurPutar').textContent = T(sm.main ? '❚❚ Jeda' : '▶ Putar');
    const gs = $('grafikSumur'); gs.onmousemove = (e) => { const r = gs.getBoundingClientRect(); sm.tikus = [e.clientX - r.left, e.clientY - r.top]; gambarGrafikSumur(); }; gs.onmouseleave = () => { sm.tikus = null; gambarGrafikSumur(); };
    gs.onclick = () => { if (sm.tTikus !== undefined && sm.tTikus !== null) { sm.t = sm.tTikus; $('sumurWaktu').value = sm.t; gambarSumur(); } };
    gambarSumur();
  }
  function putarSumur(ya) {
    sm.main = ya; $('sumurPutar').textContent = T(ya ? '❚❚ Jeda' : '▶ Putar'); cancelAnimationFrame(sm.raf);
    if (!ya) return; if (sm.t >= sm.tmaks - 1e-6) sm.t = 0; sm.waktuLalu = performance.now();
    const jalan = (kini) => { if (!sm.main || $('kotakSumur').hidden) { sm.main = false; $('sumurPutar').textContent = T('▶ Putar'); return; }
      const dt = Math.min(0.1, (kini - sm.waktuLalu) / 1000); sm.waktuLalu = kini; sm.t = Math.min(sm.tmaks, sm.t + dt * 2 * (sm.laju || 1)); $('sumurWaktu').value = sm.t; gambarSumur();
      if (sm.t >= sm.tmaks) { putarSumur(false); return; } sm.raf = requestAnimationFrame(jalan); };
    sm.raf = requestAnimationFrame(jalan);
  }
  const iSumur = (arr, t) => { const T0 = sm.d.d.t; if (t <= T0[0]) return arr[0]; for (let i = 1; i < T0.length; i++) if (t <= T0[i]) { const f = (t - T0[i - 1]) / Math.max(1e-9, T0[i] - T0[i - 1]); return arr[i - 1] + (arr[i] - arr[i - 1]) * f; } return arr[arr.length - 1]; };
  function gambarSumur() {
    const D = sm.d; if (!D) return; const p = D.p, d = D.d, t = sm.t;
    const cv = $('kanvasSumur'); cv.style.display = ''; const W = cv.clientWidth, H = cv.clientHeight; if (!W) return; const pr = window.devicePixelRatio || 1;
    const x = siapKanvas(cv, W, H, pr);
    const B = isFinite(p.B) ? p.B : 2, Hs = isFinite(p.H) ? p.H : B, nb = isFinite(p.n_b) ? Math.round(p.n_b) : 0, Db = isFinite(p.D_b) ? p.D_b : 0.15, Lb = isFinite(p.L_b) ? p.L_b : 0, Di = isFinite(p.D_i) ? p.D_i : 0.1, dh = isFinite(p['Δh_i']) ? p['Δh_i'] : 0.5, tr = isFinite(p.t_r) ? p.t_r : 4;
    const zTop = 1.2, zBot = -(Hs + Lb + 2.0), sc = (H - 16) / (zTop - zBot), xc = W * 0.5 / sc; // skala sama arah x dan z
    const X = (m) => W * 0.5 + m * sc, Z = (z) => 8 + (zTop - z) * sc;
    const h = Math.max(0, iSumur(d.h, t)), Q = iSumur(d.Q, t), R = iSumur(d.R, t), Vv = iSumur(d.V, t), L = iSumur(d.L, t), Rmaks = Math.max(...d.R) || 1;
    // langit dan tanah
    const lang = x.createLinearGradient(0, 0, 0, Z(0)); lang.addColorStop(0, '#dcecf9'); lang.addColorStop(1, '#f4f8fb'); x.fillStyle = lang; x.fillRect(0, 0, W, Z(0));
    x.fillStyle = pola.tanah || WARNA.tanah; x.fillRect(0, Z(0), W, H - Z(0));
    // kolam checkdam di kiri (sumber air)
    const kx0 = -B / 2 - 6.5, kx1 = -B / 2 - 2.2, kz = -1.3, zPipa = -0.35, zAirK = Q > 1e-6 ? zPipa + dh : kz + 0.25;
    x.fillStyle = '#e9eef2'; x.fillRect(X(kx0), Z(0), X(kx1) - X(kx0), Z(kz) - Z(0));
    x.fillStyle = WARNA.air; x.fillRect(X(kx0), Z(Math.min(0.15, zAirK)), X(kx1) - X(kx0), Z(kz) - Z(Math.min(0.15, zAirK)));
    x.strokeStyle = '#5d6b78'; x.lineWidth = 2; x.beginPath(); x.moveTo(X(kx0), Z(0.3)); x.lineTo(X(kx0), Z(kz)); x.lineTo(X(kx1), Z(kz)); x.lineTo(X(kx1), Z(0.3)); x.stroke();
    // sumur dan lubang bor
    const sx0 = -B / 2, sx1 = B / 2, sz0 = -Hs;
    x.fillStyle = '#f3efe6'; x.fillRect(X(sx0), Z(0), X(sx1) - X(sx0), Z(sz0) - Z(0));
    const xb = []; for (let k = 0; k < nb; k++) xb.push(sx0 + B * (k + 1) / (nb + 1));
    for (const bx of xb) { x.fillStyle = h > 0.005 ? WARNA.air : '#f3efe6'; x.fillRect(X(bx - Db / 2), Z(sz0), Math.max(3, X(bx + Db / 2) - X(bx - Db / 2)), Z(sz0 - Lb) - Z(sz0));
      x.strokeStyle = '#7a8793'; x.lineWidth = 1; x.setLineDash([3, 2]); x.strokeRect(X(bx - Db / 2), Z(sz0), Math.max(3, X(bx + Db / 2) - X(bx - Db / 2)), Z(sz0 - Lb) - Z(sz0)); x.setLineDash([]); }
    if (h > 0.003) { x.fillStyle = WARNA.air; x.fillRect(X(sx0), Z(sz0 + h), X(sx1) - X(sx0), Z(sz0) - Z(sz0 + h)); x.strokeStyle = '#0b4f8a'; x.lineWidth = 1.6; x.beginPath(); x.moveTo(X(sx0), Z(sz0 + h)); x.lineTo(X(sx1), Z(sz0 + h)); x.stroke(); }
    x.strokeStyle = '#6f6a5e'; x.lineWidth = 4; x.setLineDash([7, 3]); x.beginPath(); x.moveTo(X(sx0), Z(0.15)); x.lineTo(X(sx0), Z(sz0)); x.moveTo(X(sx1), Z(0.15)); x.lineTo(X(sx1), Z(sz0)); x.stroke(); x.setLineDash([]); // dinding batako porus
    x.fillStyle = '#9aa3ab'; x.fillRect(X(sx0 - 0.15), Z(0.25), X(sx1 + 0.15) - X(sx0 - 0.15), Z(0.1) - Z(0.25)); // tutup sumur
    // pipa masuk
    const pz0 = zPipa - Di / 2, pz1 = zPipa + Di / 2; x.fillStyle = Q > 1e-6 ? WARNA.air : '#e8ebee'; x.fillRect(X(kx1), Z(pz1), X(sx0) - X(kx1), Math.max(3, Z(pz0) - Z(pz1))); x.strokeStyle = '#46525e'; x.lineWidth = 1; x.strokeRect(X(kx1), Z(pz1), X(sx0) - X(kx1), Math.max(3, Z(pz0) - Z(pz1)));
    if (Q > 1e-6) { x.fillStyle = '#fff'; for (let k = 0; k < 6; k++) { const f = ((t * 6 + k / 6) % 1 + 1) % 1; x.fillRect(X(kx1 + (sx0 - kx1) * f) - 3, Z(zPipa) - 1, 6, 2); }
      if (h < Hs - 0.02) { x.fillStyle = 'rgba(11,79,138,.85)'; x.fillRect(X(sx0), Z(zPipa) - 1, Math.max(2, X(sx0 + 0.25) - X(sx0)), 2); x.fillRect(X(sx0 + 0.12), Z(zPipa), 3, Z(sz0 + h) - Z(zPipa)); } }
    // panah resapan (panjang dan kerapatan sebanding laju resap)
    const fr = Math.min(1, R / Rmaks); if (R > 1e-9 && h > 0.003) {
      x.strokeStyle = 'rgba(230,81,0,' + (0.35 + 0.55 * fr) + ')'; x.fillStyle = x.strokeStyle; x.lineWidth = 1.6; const len = 0.25 + 0.55 * fr, gerak = (t * 3) % 1;
      const panahK = (x1, z1, dx, dz) => { const a = Math.atan2(-dz, dx), o = gerak * 0.25; const ax = X(x1 + dx * o), az = Z(z1 + dz * o), bx2 = X(x1 + dx * (o + len)), bz = Z(z1 + dz * (o + len)); x.beginPath(); x.moveTo(ax, az); x.lineTo(bx2, bz); x.stroke(); x.beginPath(); x.moveTo(bx2, bz); x.lineTo(bx2 - 6 * Math.cos(a - 0.45), bz - 6 * Math.sin(a - 0.45)); x.lineTo(bx2 - 6 * Math.cos(a + 0.45), bz - 6 * Math.sin(a + 0.45)); x.closePath(); x.fill(); };
      for (let z = sz0 + 0.3; z < sz0 + h - 0.1; z += 0.5) { panahK(sx0 - 0.08, z, -1, 0); panahK(sx1 + 0.08, z, 1, 0); }
      for (let k = 0; k <= 4; k++) { const xx = sx0 + B * (k + 0.5) / 5; if (!xb.some((bx) => Math.abs(bx - xx) < 0.2)) panahK(xx, sz0 - 0.05, 0, -1); }
      for (const bx of xb) for (let z = sz0 - 0.6; z > sz0 - Lb + 0.2; z -= 1.1) { panahK(bx - 0.1, z, -1, -0.15); panahK(bx + 0.1, z, 1, -0.15); }
    }
    // muka air tanah syarat
    const zMat = sz0 - Lb - 1.5; x.strokeStyle = '#1565c0'; x.lineWidth = 1.2; x.setLineDash([6, 4]); x.beginPath(); x.moveTo(X(sx0 - 3.5), Z(zMat)); x.lineTo(X(sx1 + 3.5), Z(zMat)); x.stroke(); x.setLineDash([]);
    // label (bertepi putih agar tidak tertimpa garis)
    const tulis = (s2, px, py, al, w, tebal) => { x.font = (tebal ? '600 ' : '') + '12px Segoe UI, Arial'; x.textAlign = al || 'left'; x.lineWidth = 3.5; x.strokeStyle = 'rgba(255,255,255,.92)'; x.strokeText(s2, px, py); x.fillStyle = w || '#1d2733'; x.fillText(s2, px, py); };
    tulis(T('kolam checkdam'), X((kx0 + kx1) / 2), Z(0.3) - 6, 'center', '#1d2733', true);
    { const lx = X((kx1 + sx0) / 2), ly = Z(kz) + 22; x.strokeStyle = '#46525e'; x.lineWidth = 1; x.beginPath(); x.moveTo(lx, Z(pz0) + 2); x.lineTo(lx, ly - 12); x.stroke(); tulis(TF('pipa masuk Ø {0} m', fmt(Di, 2)), lx, ly, 'center'); }
    tulis(TF('sumur {0} × {0} × {1} m, dinding batako porus', fmt(B, 0), fmt(Hs, 0)), X(sx1 + 0.2), Z(0.25) - 8, 'left', '#1d2733', true);
    if (nb) { tulis(TF('{0} lubang bor Ø {1} m, panjang {2} m', nb, fmt(Db, 2), fmt(Lb, 0)), X(sx1 + 1.1) + 6, Z(sz0 - Lb / 2) - 4, 'left', '#1d2733', true); tulis(T('(pipa PVC berlubang + geotekstil, tanpa kerikil)'), X(sx1 + 1.1) + 6, Z(sz0 - Lb / 2) + 12, 'left'); }
    tulis(T('syarat muka air tanah: ≥ 1,5 m di bawah ujung bor'), X(sx1 + 3.5), Z(zMat) - 6, 'right', '#1565c0');
    tulis(T('tanah asli'), X(kx0) + 4, Z(sz0 - 1), 'left', '#5d4a2e');
    // tinggi air
    if (h > 0.05) { const xd = X(sx1 + 1.0) + 4; x.strokeStyle = '#0b4f8a'; x.lineWidth = 1; x.beginPath(); x.moveTo(xd, Z(sz0)); x.lineTo(xd, Z(sz0 + h)); x.moveTo(xd - 4, Z(sz0)); x.lineTo(xd + 4, Z(sz0)); x.moveTo(xd - 4, Z(sz0 + h)); x.lineTo(xd + 4, Z(sz0 + h)); x.stroke(); tulis(TF('tinggi air h = {0} m', fmt(h, 2)), xd + 8, Z(sz0 + h / 2) + 4, 'left', '#0b4f8a', true); }
    if (L > 1e-6 && h >= Hs - 0.02) tulis(TF('sumur penuh: kelebihan {0} L/s kembali ke kolam', fmt(L * 1000, 1)), X((kx1 + sx0) / 2), Z(0.3) - 24, 'center', '#0b4f8a', true);
    if (h <= 0.003 && t > tr) tulis(T('sumur sudah kosong, siap menerima hujan berikutnya'), W / 2, 26, 'center', '#1b6e3a', true);
    // informasi
    const fase = t < tr ? TF('hujan berlangsung ({0} jam pertama), air masuk {1} L/s', fmt(tr, 0), fmt(Q * 1000, 1)) : TF('hujan sudah berhenti {0} jam lalu', fmt(t - tr, 1));
    $('sumurInfo').textContent = TF('t = {0} jam: {1}. Tinggi air {2} m, volume {3} m³, meresap {4} L/s.', fmt(t, 1), fase, fmt(h, 2), fmt(Vv, 2), fmt(R * 1000, 2)) + (D.cek ? ' ' + T('Excel') + ': ' + T(D.cek) : '');
    $('sumurT').textContent = fmt(t, 1) + ' ' + T('jam');
    gambarGrafikSumur();
  }
  function gambarGrafikSumur() {
    const D = sm.d; if (!D) return; const d = D.d, p = D.p, tr = isFinite(p.t_r) ? p.t_r : 4;
    const cv = $('grafikSumur'); const W = cv.clientWidth, H = cv.clientHeight; if (!W) return; const pr = window.devicePixelRatio || 1;
    const x = siapKanvas(cv, W, H, pr);
    const pad = { l: 52, r: 16, t: 26, b: 30 }, gap = 30, ph = (H - pad.t - pad.b - gap) / 2; const t1 = sm.tmaks;
    const X = (t) => pad.l + (W - pad.l - pad.r) * t / t1;
    const n = d.t.findIndex((t) => t > t1 + 1e-9); const N = n < 0 ? d.t.length : n + 1;
    const panel = [[T('tinggi air dalam sumur h (m)'), d.h.map((v) => v), '#0372c2', 2], [T('laju resap ke tanah (L/s)'), d.R.map((v) => v * 1000), '#e65100', 3]];
    sm.tTikus = null; let tt = null; if (sm.tikus && sm.tikus[0] >= pad.l && sm.tikus[0] <= W - pad.r) { tt = Math.max(0, Math.min(t1, (sm.tikus[0] - pad.l) / (W - pad.l - pad.r) * t1)); sm.tTikus = tt; }
    panel.forEach(([judul, v, warna, des], k) => {
      const y0 = pad.t + k * (ph + gap), vmax = Math.max(...v.slice(0, N), 1e-6) * 1.12, st2 = niceStep(vmax / 4), ymax = Math.ceil(vmax / st2) * st2; const Y = (q) => y0 + ph - ph * q / ymax;
      x.fillStyle = 'rgba(3,114,194,.08)'; x.fillRect(X(0), y0, X(Math.min(tr, t1)) - X(0), ph); // pita hujan
      x.strokeStyle = '#e3e8ed'; x.lineWidth = 1; x.font = '11px Segoe UI, Arial'; x.fillStyle = '#4a5663'; x.textAlign = 'right';
      for (let q = 0; q <= ymax + 1e-9; q += st2) { x.beginPath(); x.moveTo(pad.l, Y(q)); x.lineTo(W - pad.r, Y(q)); x.stroke(); x.fillText(fmt(q, st2 < 0.1 ? 2 : st2 < 1 ? 1 : 0), pad.l - 6, Y(q) + 4); }
      x.textAlign = 'left'; x.fillStyle = '#1d2733'; x.font = '600 12px Segoe UI, Arial'; x.fillText(judul, pad.l, y0 - 8);
      if (k === 0) { x.font = '11px Segoe UI, Arial'; x.fillStyle = '#4a5663'; x.textAlign = 'left'; x.fillText(TF('pita biru muda = hujan {0} jam, air masuk {1} L/s', fmt(tr, 0), fmt(Math.max(...d.Q) * 1000, 1)), X(Math.min(tr, t1)) + 6, y0 + 12); }
      x.beginPath(); for (let i = 0; i < N; i++) { const px = X(Math.min(d.t[i], t1)), py = Y(v[i]); i ? x.lineTo(px, py) : x.moveTo(px, py); } x.strokeStyle = warna; x.lineWidth = 2; x.stroke();
      // saat ini
      const vc = iSumur(v, sm.t); x.strokeStyle = '#1d2733'; x.lineWidth = 1; x.setLineDash([3, 3]); x.beginPath(); x.moveTo(X(sm.t), y0); x.lineTo(X(sm.t), y0 + ph); x.stroke(); x.setLineDash([]);
      x.fillStyle = warna; x.beginPath(); x.arc(X(sm.t), Y(vc), 4.5, 0, 7); x.fill(); x.strokeStyle = '#fff'; x.lineWidth = 2; x.stroke();
      if (tt !== null) { const vt = iSumur(v, tt); x.strokeStyle = '#8a939c'; x.lineWidth = 1; x.beginPath(); x.moveTo(X(tt), y0); x.lineTo(X(tt), y0 + ph); x.stroke(); x.fillStyle = warna; x.beginPath(); x.arc(X(tt), Y(vt), 4, 0, 7); x.fill();
        const s2 = fmt(vt, des) + (k === 0 ? ' m' : ' L/s') + '  (t = ' + fmt(tt, 1) + ' ' + T('jam') + ')'; x.font = '600 12px Segoe UI, Arial'; const w2 = x.measureText(s2).width + 12, bx = Math.min(W - pad.r - w2, X(tt) + 8);
        x.fillStyle = 'rgba(255,255,255,.95)'; x.strokeStyle = '#c9d1d9'; x.fillRect(bx, y0 + 4, w2, 20); x.strokeRect(bx, y0 + 4, w2, 20); x.fillStyle = '#1d2733'; x.textAlign = 'left'; x.fillText(s2, bx + 6, y0 + 18); }
    });
    // sumbu waktu
    x.fillStyle = '#4a5663'; x.font = '11px Segoe UI, Arial'; x.textAlign = 'center'; const sx = niceStep(t1 / 8);
    for (let t = 0; t <= t1 + 1e-9; t += sx) x.fillText(fmt(t, 0), X(t), H - pad.b + 14); x.fillText(T('waktu sejak hujan mulai (jam)'), (pad.l + W - pad.r) / 2, H - 4);
    if (isFinite(D.tKosong) && D.tKosong <= t1) { const y0 = pad.t, y1 = pad.t + ph; x.strokeStyle = '#1b6e3a'; x.lineWidth = 1.2; x.setLineDash([5, 3]); x.beginPath(); x.moveTo(X(D.tKosong), y0); x.lineTo(X(D.tKosong), y1); x.stroke(); x.setLineDash([]);
      x.font = '600 11.5px Segoe UI, Arial'; x.textAlign = 'right'; x.lineWidth = 3; x.strokeStyle = 'rgba(255,255,255,.92)'; const s3 = TF('kosong di jam {0} ({1} jam setelah hujan)', fmt(D.tKosong, 1), fmt(D.tKosong - tr, 1)); x.strokeText(s3, X(D.tKosong) - 5, y0 + 30); x.fillStyle = '#1b6e3a'; x.fillText(s3, X(D.tKosong) - 5, y0 + 30); }
  }
  // ---------- Drainase, tirai injeksi, parit halang, koperan (lembar 19) ----------
  const S19 = '19_DRAINASE_TIRAI';
  const PILIH19 = { La: [1, 'La'], Lb: [1, 'Lb'], Ba: [1, 'Ba'], Bb: [1, 'Bb'], Bc: [1, 'Bc'], L2: [2, 'L2'], L3: [2, 'L3'], B1: [2, 'B1'], B2: [2, 'B2'], B3: [2, 'B3'], B4: [2, 'B4'], B5: [2, 'B5'],
    CD: [3, 'Tipe standar'], CDB: [3, 'Tipe standar'], CDT: [3, 'Tipe standar'], BK10: [5, 'H 10 m'], BK11: [5, 'H 11 m'],
    BGU: [6, 'BG hulu'], BGD: [6, 'BG hilir'], K1: [7, 'Kolam 1 Latuppa'], K2: [7, 'Kolam 2 Latoppo'], KB: [7, 'Kolam Battang'], FW: [8, 'RCP D 2,5 m'] };
  // ---------- Analisis lain dari Excel: kolam retensi Bd (02 langkah 13), SF kering (15), FEM air + batu (23), mangrove (24) ----------
  // kolom bangunan dicari dari teks kepala tabel tiap langkah; satu bangunan boleh punya beberapa kolom (mis. BK11 lereng hulu dan hilir)
  const LAIN = [
    { id: 'kotakBdKolam', S: '02_BENDUNG', langkah: [13], judul: 'Kolam retensi Bd di hulu bendung (lembar 02 langkah 13)', lompat: 'Kolam retensi Bd', nama: { Bd: ['Bd'], KBd: ['Bd'] } },
    { id: 'kotakSF', S: '15_SF_KERING', judul: 'Faktor keamanan kondisi kering (lembar 15)', lompat: 'SF kondisi kering', apa: 2,
      nama: { La: ['Bendung La'], Lb: ['Bendung Lb'], Ba: ['Bendung Ba'], Bb: ['Bendung Bb'], Bc: ['Bendung Bc'], Bd: ['Bendung Bd'], L2: ['Sabo L2'], L3: ['Sabo L3'], B1: ['Sabo B1'], B2: ['Sabo B2'], B3: ['Sabo B3'], B4: ['Sabo B4'], B5: ['Sabo B5'],
        CD: ['Checkdam tipe'], CDB: ['Checkdam tipe'], CDT: ['Checkdam tipe'], K1: ['Kolam 1 bendung keluar', 'Lereng Kolam 1'], K2: ['Kolam 2 Latoppo pelimpah'], KB: ['Kolam Battang bendung'],
        BGU: ['BG hulu'], BGD: ['BG hilir'], BK11: ['BK11 lereng hulu', 'BK11 lereng hilir'], TL: ['Tebing Latuppa N+T'], FW: ['RCP D 2,5 m'] } },
    // lapis beton K-300 muka hulu dan puncak (tebal dari FEM 23), langkah dicari dari judulnya agar tidak bergantung nomor langkah
    { id: 'kotakTebing02', S: '02_BENDUNG', cari: /Tinggi tebing saluran eksisting dan ruas tanggul/, judul: 'Tinggi tebing saluran eksisting dan ruas tanggul (lembar 02)', lompat: 'Tebing dan tanggul', nama: { La: ['La'], Lb: ['Lb'], Ba: ['Ba'], Bb: ['Bb'], Bc: ['Bc'], Bd: ['Bd'] } },
    { id: 'kotakTebing03', S: '03_SABO', cari: /Tinggi tebing saluran eksisting dan ruas tanggul/, judul: 'Tinggi tebing saluran eksisting dan ruas tanggul (lembar 03)', lompat: 'Tebing dan tanggul', nama: { L2: ['L2'], L3: ['L3'], B1: ['B1'], B2: ['B2'], B3: ['B3'], B4: ['B4'], B5: ['B5'] } },
    { id: 'kotakTebing04', S: '04_CHECKDAM', cari: /Tinggi tebing saluran eksisting dan ruas tanggul/, judul: 'Tinggi tebing saluran eksisting dan ruas tanggul (lembar 04)', lompat: 'Tebing dan tanggul', nama: { CD: ['Tipe standar'], CDB: ['Tipe standar'], CDT: ['Tipe standar'] } },
    { id: 'kotakLapis02', S: '02_BENDUNG', cari: /Lapis beton pelindung K-300/, judul: 'Lapis beton pelindung K-300 muka hulu dan puncak (lembar 02, tebal dari FEM 23)', lompat: 'Lapis beton K-300', nama: { La: ['La'], Lb: ['Lb'], Ba: ['Ba'], Bb: ['Bb'], Bc: ['Bc'], Bd: ['Bd'] } },
    { id: 'kotakLapis03', S: '03_SABO', cari: /Lapis beton pelindung K-300/, judul: 'Lapis beton pelindung K-300 muka hulu dan puncak (lembar 03, tebal dari FEM 23)', lompat: 'Lapis beton K-300', nama: { L2: ['L2'], L3: ['L3'], B1: ['B1'], B2: ['B2'], B3: ['B3'], B4: ['B4'], B5: ['B5'] } },
    { id: 'kotakLapis04', S: '04_CHECKDAM', cari: /Lapis beton pelindung K-300/, judul: 'Lapis beton pelindung K-300 muka hulu dan puncak (lembar 04, tebal dari FEM 23)', lompat: 'Lapis beton K-300', nama: { CD: ['Tipe standar'], CDB: ['Tipe standar'], CDT: ['Tipe standar'] } },
    { id: 'kotak25', get S() { return S25; }, get judul() { return S25 === '25_BENDUNGAN_50M' ? 'Perhitungan bendungan urugan (lembar 25)' : 'Perhitungan bendungan urugan (lembar 26)'; }, lompat: 'Perhitungan bendungan urugan', apa: 2, nama: { P1: ['Bendungan P1 cabang barat'], BA50: ['Bendungan Battang 182.021'], BDL21: ['Bendungan Latuppa'] } },
    { id: 'kotakMangrove', S: '24_MANGROVE', judul: 'Sabuk mangrove pantai Battang sampai Latuppa (lembar 24)', lompat: 'Sabuk mangrove', apa: 2, nama: { MG: ['Battang sampai Latuppa|Latuppa'], MGB: ['Battang sampai Latuppa|Battang'], MGT: ['Battang sampai Latuppa|Boting'] } }
  ];
  function isiLain() {
    const wadah = $('kotakLainWadah'); if (!wadah) return;
    if (!wadah.childElementCount) wadah.innerHTML = LAIN.map((c) => '<div class="kotak-dalam tambahan" id="' + c.id + '" hidden><div class="sub"></div><p class="kecil"></p><div class="isiLain"></div></div>').join('');
    for (const c of LAIN) {
      const box = $(c.id); const nm = window.WB[c.S] ? c.nama[st.b.id] : null; let h = '', aman = 0, total = 0;
      const nCari = c.cari ? cariLangkah(c.S, c.cari).n : null; if (c.cari && !nCari) { box.hidden = true; continue; }
      if (nm) for (const n of nm) { const R = tabelLangkah(c.S, (k, kep) => ((c.langkah && !c.langkah.includes(k)) || (c.cari && k !== nCari) ? 0 : n.split('|').map((x) => kep[x]).find(Boolean) || 0)); if (!R.h) continue; h += (nm.length > 1 ? '<div class="sub kecil">' + esc(T(n.split('|')[0])) + '</div>' : '') + R.h; aman += R.aman; total += R.total; }
      box.hidden = !h; if (!h) continue;
      box.querySelector('.sub').innerHTML = esc(T(c.judul)) + ' <span class="kecil">' + (total ? TF('{0} dari {1} cek aman', aman, total) : '') + '</span>';
      const p = box.querySelector('p'); p.hidden = !c.apa; if (c.apa) p.innerHTML = rumus(String(teksL(c.S, c.apa, 1)));
      if (c.gambar) h += '<details><summary><b>' + esc(T(c.gambar[1])) + '</b></summary><figure class="gambar18"><a href="' + c.gambar[0] + '" target="_blank"><img src="' + c.gambar[0] + '" alt="' + esc(T(c.gambar[1])) + '"></a></figure></details>';
      box.querySelector('.isiLain').innerHTML = h;
    }
    isiSvMuara(); isiTanggulG(); isiRevisi(); isiReduksi(); isiRuntuh(); isiSedimen();
  }
  // ---------- Excel revisi: reduksi debit per bangunan (06 langkah 6D) dan tabel desain revisi per bangunan ----------
  const S06 = '06_REDUKSI_BANGUNAN';
  const REVISI = {
    BDL21: { red: 'Latuppa: Bendungan L21', lembar: [['03_BENDUNGAN', 'L21'], ['03B_NERACA_AIR_WADUK', 'L21']] },
    P1: { red: 'Battang: Bendungan P1', lembar: [['03_BENDUNGAN', 'P1'], ['03B_NERACA_AIR_WADUK', 'P1']] }, BA50: { red: 'Battang: Bendungan Battang', lembar: [['03_BENDUNGAN', 'B021'], ['03B_NERACA_AIR_WADUK', 'B021']] },
    K1: { red: 'Latuppa: Kolam 1' }, K2: { red: 'Latuppa: Kolam 2' }, CD: { red: 'Latuppa: Checkdam' }, FW: { red: 'Latuppa: Floodway', lembar: [['01_FLOODWAY_BARU', 'Nilai'], ['02_KOLAM_INLET', 'Nilai']] },
    Bd: { red: ['Battang: Bendung dan kolam retensi Bd', 'Battang: Bendung Bd'] }, CDB: { red: 'Battang: Checkdam' }, BGD: { red: 'Battang: Bendung gerak hilir' }, KB: { bertahap: 'B7 ' },
    MG: { lembar: [['04_DINDING_MANGROVE', 'Latuppa'], ['05_TANAMAN', 'Nilai']] }, MGB: { lembar: [['04_DINDING_MANGROVE', 'Battang'], ['05_TANAMAN', 'Nilai']] }, MGT: { lembar: [['04_DINDING_MANGROVE', 'Boting'], ['05_TANAMAN', 'Nilai']] }
  };
  const KUNING_R = {}; for (const s in (window.WBR_KUNING || {})) KUNING_R[s] = new Set(window.WBR_KUNING[s]);
  const a1R = (r, c) => { let t = '', n = c; while (n > 0) { const m = (n - 1) % 26; t = String.fromCharCode(65 + m) + t; n = Math.floor((n - 1) / 26); } return t + r; };
  function nilaiR(S, r, c) { // sel kuning boleh diubah (sama dengan Excel), sel lain ditampilkan
    const v = selL(S, r, c); const ku = KUNING_R[S] && KUNING_R[S].has(a1R(r, c)) && typeof v === 'number';
    if (ku) return '<input type="number" class="isian-r" step="any" data-s="' + S + '" data-r="' + r + '" data-c="' + c + '" value="' + v + '">';
    if (v === '' || v == null) return '';
    if (typeof v === 'number') return fmt(v, Number.isInteger(v) || Math.abs(v) >= 1000 ? 0 : v !== 0 && Math.abs(v) < 0.1 ? 4 : undefined);
    if (/^(AMAN|OK)\b/.test(v)) return '<span class="lencana ok">' + rumus(T(v)) + '</span>';
    if (/^(TIDAK|kurang|pusaran|meluap)/i.test(v)) return '<span class="lencana tidak">' + rumus(T(v)) + '</span>';
    return rumus(T(String(v)));
  }
  // satu lembar Excel revisi: tiap 'LANGKAH nX.' jadi satu bagian; tabel 'Uraian' ditampilkan kolom kol, tabel lain ditampilkan utuh (baris disaring awalan kol bila kolom pertama berisi nama bangunan)
  function tabelRevisi(S, kol) {
    const g = window.WB[S]; if (!g) return ''; const n = g.length; let h = '', buka = false, mode = '', kep = {}, kolK = 0, pertama = true, lebar = 0, lewatBlok = false, kolPilih = null;
    const KODE = /^(L21|H10|P1|B021)$/;
    const tutup = () => { if (mode === 'grid' || mode === 'kv') h += '</table>'; mode = ''; if (buka) h += '</details>'; buka = false; };
    const isi = (r) => { const row = g[r - 1] || []; let k = 0; for (let c = 0; c < row.length; c++) if (row[c] !== null && row[c] !== '') k++; return k; };
    for (let r = 1; r <= n; r++) {
      const A0 = teksL(S, r, 1), A = A0 == null ? '' : String(A0), Ar0 = selL(S, r, 1), Ar = Ar0 == null ? '' : String(Ar0); /* Ar: teks asli Excel untuk pengenalan tabel (A sudah diterjemahkan) */ const mL = /^LANGKAH (\d+[A-Z]?)\. (.*)$/.exec(String((g[r - 1] || [])[0] || ''));
      if (mL) { tutup(); lewatBlok = false; kolPilih = null; if (/biaya/i.test(mL[2])) { buka = false; mode = 'lewat'; continue; } h += '<details' + (pertama ? ' open' : '') + '><summary><b>' + rumus(A) + '</b></summary>'; buka = true; pertama = false; continue; }
      if (!buka) continue; const k = isi(r); if (!k) { if (mode === 'grid') { h += '</table>'; mode = ''; } continue; }
      if (Ar === 'Uraian') { if (mode === 'grid' || mode === 'kv') h += '</table>'; kep = {}; (g[r - 1] || []).forEach((t, i) => { if (t && kep[t] === undefined) kep[String(t)] = i + 1; }); kolK = kep[kol] || kep['Nilai'] || 3; mode = 'kv'; kolPilih = null; h += '<table class="t17">'; continue; }
      if (k === 1 && A) { if (mode === 'kv' || mode === 'grid') { h += '</table>'; mode = ''; } const mb = /^Bendungan (\S+)$/.exec(Ar); lewatBlok = !!(mb && KODE.test(mb[1]) && KODE.test(kol) && mb[1] !== kol); if (!lewatBlok) h += '<p class="kecil">' + rumus(A) + '</p>'; continue; } // tabel per bendungan (03B langkah 3K): hanya bendungan halaman ini
      if (lewatBlok) continue;
      { const row = g[r - 1] || []; if (mode === 'kv' && k >= 4 && row.filter((v) => v !== null && v !== '').every((v) => typeof v === 'string' && !v.startsWith('='))) { h += '</table>'; mode = ''; } } // kepala tabel lebar sesudah tabel Uraian
      if (mode === 'kv') {
        if (/biaya|harga/i.test(Ar)) continue; const B = teksL(S, r, 2), sat = kep['Satuan'] ? teksL(S, r, kep['Satuan']) : '', rum = kep['Rumus'] ? teksL(S, r, kep['Rumus']) : '', sum = kep['Sumber atau acuan'] ? teksL(S, r, kep['Sumber atau acuan']) : kep['Sumber'] ? teksL(S, r, kep['Sumber']) : '';
        h += '<tr><td>' + rumus(A) + (B ? ' <i>' + rumus(String(B)) + '</i>' : '') + (rum ? '<div class="rumus">' + rumus(String(rum)) + '</div>' : '') + (sum ? '<div class="sumber">' + rumus(String(sum)) + '</div>' : '') + '</td><td class="nilai">' + nilaiR(S, r, kolK) + '</td><td class="satuan">' + rumus(String(sat || '')) + '</td></tr>'; continue;
      }
      if (mode !== 'grid' && k >= 3) { // kepala tabel lebar
        const row = g[r - 1]; lebar = row.length; while (lebar > 0 && (row[lebar - 1] === null || row[lebar - 1] === '')) lebar--;
        const kc = [], kr = []; for (let c = 1; c <= lebar; c++) { kc.push(String(teksL(S, r, c) || '')); const v = selL(S, r, c); kr.push(v == null ? '' : String(v)); } if (kr.some((t) => /biaya|harga/i.test(t))) { mode = 'lewat2'; continue; }
        kolPilih = KODE.test(kol) && kr.some((t) => /^(L21|H10|P1|B021) /.test(t)) ? kr.map((t, i) => i === 0 || t.startsWith(kol + ' ')) : null; // tabel lebar berkolom per bendungan (03B langkah 3L)
        h += '<table class="t17 grid-r"><tr>' + kc.map((t, i) => (kolPilih && !kolPilih[i] ? '' : '<th>' + rumus(kolPilih && i ? T(kr[i].slice(kol.length + 1)) : t) + '</th>')).join('') + '</tr>'; mode = 'grid'; continue;
      }
      if (mode === 'grid') { if (kol !== 'Nilai' && /^(L21|H10|P1|B021)$/.test(String((g[r - 1] || [])[0])) && String(g[r - 1][0]) !== kol) continue;
        h += '<tr>' + Array.from({ length: lebar }, (_, i) => (kolPilih && !kolPilih[i] ? '' : '<td' + (i ? ' class="nilai"' : '') + '>' + (i ? nilaiR(S, r, i + 1) : rumus(A)) + '</td>')).join('') + '</tr>'; }
    }
    tutup(); return h;
  }
  function reduksiBangunan(b) { // 06 langkah 6D: baris bangunan pada tiap kala ulang; langkah 6B/6C untuk bangunan yang hanya ada di skenario bertahap
    const g = window.WB[S06]; const R = REVISI[b.id]; if (!g || !R) return ''; let rows = [];
    if (R.red) { let kala = '';
      for (let r = 1; r <= g.length; r++) { const A = String((g[r - 1] || [])[0] || ''); const m = /^Reduksi per bangunan (Q\d+)$/.exec(A); if (m) { kala = m[1]; continue; }
        if (kala && [].concat(R.red).some((p) => A.startsWith(p))) rows.push([kala, selL(S06, r, 3), selL(S06, r, 4), selL(S06, r, 5), selL(S06, r, 8), selL(S06, r, 9), selL(S06, r, 12)]); }
      if (!rows.length) return '';
      return '<table class="t17 grid-r"><tr><th>' + [T('Kala ulang'), T('Q masuk di lokasi (m³/s)'), T('Q keluar di lokasi (m³/s)'), T('Reduksi di lokasi (m³/s)'), T('Dampak di titik kontrol hilir ΔQ (m³/s)'), T('Dampak (%)'), T('Berkurangnya volume luapan (ribu m³)')].join('</th><th>') + '</th></tr>'
        + rows.map((x) => '<tr><td>' + x[0] + '</td>' + x.slice(1).map((v, i) => '<td class="nilai">' + (v === '' ? '–' : fmt(i === 4 ? 100 * v : v, i === 4 ? 1 : 2) + (i === 4 ? ' %' : '')) + '</td>').join('') + '</tr>').join('') + '</table>';
    }
    let kala = '', das = '';
    for (let r = 1; r <= g.length; r++) { const A = String((g[r - 1] || [])[0] || ''); const m = /^(Latuppa|Battang) (Q\d+)$/.exec(A); if (m) { das = m[1]; kala = m[2]; continue; }
      if (kala && A.startsWith(R.bertahap)) rows.push([kala, selL(S06, r, 2), selL(S06, r, 3), selL(S06, r, 4)]); }
    if (!rows.length) return '';
    return '<table class="t17 grid-r"><tr><th>' + [T('Kala ulang'), T('Q puncak titik kontrol (m³/s)'), T('ΔQ terhadap langkah sebelumnya (m³/s)'), T('Reduksi terhadap eksisting (%)')].join('</th><th>') + '</th></tr>'
      + rows.map((x) => '<tr><td>' + x[0] + '</td><td class="nilai">' + fmt(x[1], 1) + '</td><td class="nilai">' + fmt(x[2], 2) + '</td><td class="nilai">' + fmt(100 * x[3], 1) + ' %</td></tr>').join('') + '</table>';
  }
  // ---------- Reduksi debit oleh bangunan ini: tabel di lokasi dan di titik kontrol hilir (Excel revisi 06 langkah 6A sampai 6E, 03), hidrograf seperti penelusuran banjir (DATA_HIDROGRAF) ----------
  const SH = 'DATA_HIDROGRAF';
  const TAHAP_H = { K1: ['Latuppa L0 eksisting', 'L1 Kolam 1'], BDL21: ['L1 Kolam 1', 'L2 + L21'], FW: ['L2 + L21', 'L3 + floodway'], K2: ['L3 + floodway', 'L4 + Kolam 2 + checkdam', 'Kolam 2 dan checkdam'], CD: ['L3 + floodway', 'L4 + Kolam 2 + checkdam', 'Kolam 2 dan checkdam'],
    BA50: ['Battang B0 eksisting', 'B2 Bendungan Battang H 50'], P1: ['B2 Bendungan Battang H 50', 'B3 + P1'], Bd: ['B3 + P1', 'B6 + Bd + checkdam + BG hilir', 'Bd, checkdam dan bendung gerak hilir'], CDB: ['B3 + P1', 'B6 + Bd + checkdam + BG hilir', 'Bd, checkdam dan bendung gerak hilir'], BGD: ['B3 + P1', 'B6 + Bd + checkdam + BG hilir', 'Bd, checkdam dan bendung gerak hilir'],
    TL: ['Latuppa L0 eksisting', 'L4 + Kolam 2 + checkdam'], TB: ['Battang B0 eksisting', 'B6 + Bd + checkdam + BG hilir'],
    KB: ['B6 + Bd + checkdam + BG hilir', 'B7 + Kolam Battang'],
    CDT: ['Boting muara tanpa checkdam (HEC-HMS 4.14)', 'Boting muara dengan checkdam (HEC-HMS 4.14)'], TT: ['Boting muara tanpa checkdam (HEC-HMS 4.14)', 'Boting muara dengan checkdam (HEC-HMS 4.14)'] };
  const EKS_H = { Latuppa: 'Latuppa L0 eksisting', Battang: 'Battang B0 eksisting' }, KAP_KOL = { Latuppa: 3, Battang: 4, Boting: 5 }, TITIK = { Latuppa: 'hilir Kolam 1', Battang: 'outlet Kolam Battang', Boting: 'muara Boting' };
  const W_SEBELUM = '#257de0', W_SESUDAH = '#f47230', W_EKS = '#8a949e'; // lolos validator palet (CVD), sama dengan warna grafik sensitivitas
  const SHK = 'DATA_HIDROGRAF_KALA';
  function kalaHidro() { const g = window.WB[SHK]; const out = ['Q25']; if (g) for (const v of g[0] || []) { const m = typeof v === 'string' && / (Q\d+)$/.exec(v); if (m && !out.includes(m[1])) out.push(m[1]); } return out.sort((a, c) => +a.slice(1) - +c.slice(1)); }
  function seriHidro(nama, kk) { // kk selain Q25: lembar DATA_HIDROGRAF_KALA (judul '<nama> Qxx'); Q25: DATA_HIDROGRAF
    if (kk && kk !== 'Q25' && window.WB[SHK]) { const g = window.WB[SHK], c = (g[0] || []).findIndex((v) => v === nama + ' ' + kk); if (c >= 0) { const t = [], v = []; for (let r = 1; r < g.length; r++) { const x = num(book.get(SHK, r, 0)); if (!isFinite(x)) break; t.push(x); v.push(num(book.get(SHK, r, c)) || 0); } return { t, v }; } }
    const g = window.WB[SH]; if (!g) return null; const c = (g[0] || []).findIndex((v) => v === nama); if (c < 0) return null; const t = [], v = []; for (let r = 1; r < g.length; r++) { const x = num(book.get(SH, r, 0)); if (!isFinite(x)) break; t.push(x); v.push(num(book.get(SH, r, c)) || 0); } return { t, v }; }
  function kalimat06(re) { const g = window.WB[S06] || []; for (let r = 1; r <= g.length; r++) { const m = re.exec(String(selL(S06, r, 1) || '')); if (m) return m[0]; } return ''; }
  const pctR = (a, b) => (b > 0 ? fmt(100 * a / b, 1) + ' %' : '–');
  function tabelRed(kep, rows) { const kP = st.b ? st.kala[st.b.id] || (st.ser && st.ser.kunci) || 'Q25' : ''; return '<table class="t17 grid-r"><tr><th>' + kep.map((k) => esc(T(k))).join('</th><th>') + '</th></tr>' + rows.map((x) => '<tr' + (String(x[0]) === kP ? ' class="pilih"' : '') + '><td>' + esc(T(String(x[0]))) + '</td>' + x.slice(1).map((v) => '<td class="nilai">' + v + '</td>').join('') + '</tr>').join('') + '</table>'; }
  function tabel6F(b, kk) { // Excel revisi 06 langkah 6F: Q masuk, Q keluar, reduksi debit, genangan tanpa/dengan, reduksi genangan per kala ulang
    const g = window.WB[S06] || [], iH = g.findIndex((x) => x && x[0] === 'Kode' && x[2] === 'Kala ulang'); if (iH < 0) return '';
    const kep = g[iH].slice(2, 9).map((v) => String(v == null ? '' : v)), rows = []; let sumber = '';
    const n = (r, c) => num(book.get(S06, r, c)), dQ = (v) => (isFinite(v) ? fmt(v, 1) : '–'), dA = (v) => (isFinite(v) ? fmt(v, 0) : '–'), dP = (v) => (!isFinite(v) ? '–' : v > 0 && v < 0.0005 ? '< ' + fmt(0.1, 1) + ' %' : fmt(100 * v, 1) + ' %');
    for (let r = iH + 1; r < g.length; r++) { const x = g[r] || []; if (x[0] === null || x[0] === undefined || x[0] === '') break; if (String(x[0]) !== b.id) continue;
      const kala = String(book.get(S06, r, 2)); rows.push({ kala, v: [dQ(n(r, 3)), dQ(n(r, 4)), dP(n(r, 5)), dA(n(r, 6)), dA(n(r, 7)), dP(n(r, 8))] }); if (!sumber) sumber = String(book.get(S06, r, 9) || ''); }
    if (!rows.length) return '';
    return '<div class="sub kecil">' + esc(TF('Q inflow, Q outflow dan reduksi genangan {0} per kala ulang', T(b.nama))) + '</div><div class="tabel-geser"><table class="t17 grid-r t6f"><tr><th>' + kep.map((k) => esc(T(k))).join('</th><th>') + '</th></tr>' +
      rows.map((x) => '<tr' + (x.kala === kk ? ' class="pilih"' : '') + '><td>' + esc(T(x.kala)) + '</td>' + x.v.map((v) => '<td class="nilai">' + esc(v) + '</td>').join('') + '</tr>').join('') + '</table></div>' +
      '<p class="kecil sumber">' + esc(T('Sumber: Excel desain akhir lembar 06 langkah 6F.')) + (sumber ? ' ' + esc(T(sumber)) : '') + '</p>';
  }
  // ---------- keruntuhan bendungan (Excel pelengkap ujian lembar 06_KERUNTUHAN, rumus hidup; 00_RINGKASAN) ----------
  const SP6 = 'P06_KERUNTUHAN', SP0 = 'P00_RINGKASAN';
  const RUNTUH = {
    P1: { kol: 'CD', baris: [8, 9, 10, 11, 12, 13, 14, 15, 16, 36, 37, 38, 39, 40, 45, 46], kepala: 7, sat: 'G', hb: 10, prop: { kepala: 19, r0: 20, r1: 32, kol: 'ABCDH' }, gambar: 'runtuh_P15.jpg', judulGambar: 'P15' },
    BA50: { kol: 'EF', baris: [8, 9, 10, 11, 12, 13, 14, 15, 16, 36, 37, 38, 39, 40, 45, 46], kepala: 7, sat: 'G', hb: 10, prop: { kepala: 19, r0: 20, r1: 32, kol: 'AEFGI' }, gambar: 'runtuh_P15.jpg', judulGambar: 'P15' },
    BDL21: { kol: 'CDE', baris: [51, 52, 53, 54, 55, 56, 57, 58, 59, 61, 62, 76, 77, 78, 79, 80, 81, 86, 87], kepala: 50, sat: 'H', hb: 53, prop: { kepala: 63, r0: 64, r1: 74, kol: 'ABCDEFGH' }, gambar: 'runtuh_P16.jpg', judulGambar: 'P16' } };
  function isiRuntuh() {
    const box = $('kotakRuntuh'); if (!box) return; const b = st.b, R = b && RUNTUH[b.id], g = window.WB[SP6], g0 = window.WB[SP0]; if (!R || !g) { box.hidden = true; return; }
    const ci = (L) => L.charCodeAt(0) - 65, v = (r, L) => { const x = book.get(SP6, r - 1, ci(L)); return XL.isErr(x) ? null : x; }, tk = (r, c) => { const x = (g[r - 1] || [])[c]; return x == null ? '' : String(x); };
    const fA = (x) => { if (x === null || x === undefined || x === '') return '–'; if (typeof x === 'string' && !isFinite(Number(x))) return esc(T(x)); const n = num(x); if (!isFinite(n)) return '–'; const a = Math.abs(n); return fmt(n, a >= 100 ? 0 : Math.abs(n * 10 - Math.round(n * 10)) > 1e-6 ? 2 : 1); };
    const cari0 = (re) => { const r = (g0 || []).findIndex((x) => x && re.test(String(x[0] || ''))); return r >= 0 ? String(g0[r][1] || '') : ''; };
    let h = '';
    const ring = cari0(/^Keruntuhan$/); if (ring) h += '<p>' + esc(T(ring)) + '</p>';
    h += '<p class="kecil">' + esc(T(tk(2, 0))) + '</p>';
    // beda tinggi bendungan analisis keruntuhan dengan desain sekarang (Excel desain akhir lembar 03)
    const Hr = num(v(R.hb, R.kol[0])), Hd = b.seriR ? r03(b, /^Tinggi bendungan \(dasar ke puncak\)/) : NaN; if (isFinite(Hr) && isFinite(Hd) && Math.abs(Hr - Hd) > 0.05) h += '<p class="kecil"><b>' + esc(TF('Analisis keruntuhan di Excel pelengkap memakai tinggi rekahan {0} m; tinggi bendungan desain {1} m (Excel desain akhir lembar 03), jadi debit puncak runtuh sebenarnya sedikit lebih besar.', fmt(Hr, 2), fmt(Hd, 2))) + '</b></p>';
    // parameter rekahan dan dampak
    h += '<div class="sub kecil">' + esc(TF('Parameter rekahan, debit puncak dan dampak {0}', T(b.nama))) + '</div><div class="tabel-geser"><table class="t17 grid-r t-param"><tr><th>' + esc(T('Uraian')) + '</th><th>' + esc(T('Simbol')) + '</th>' + [...R.kol].map((L) => '<th>' + esc(T(tk(R.kepala, ci(L)))) + '</th>').join('') + '<th>' + esc(T('Satuan')) + '</th></tr>';
    for (const r of R.baris) { const lab = tk(r, 0); if (!lab) continue; const dip = /dipakai|Kelas bahaya|Penduduk terdampak$/.test(lab);
      h += '<tr' + (dip ? ' class="pilih"' : '') + '><td>' + esc(T(lab)) + '</td><td>' + rumus(esc(tk(r, 1))) + '</td>' + [...R.kol].map((L) => '<td>' + (dip ? '<b>' + fA(v(r, L)) + '</b>' : fA(v(r, L))) + '</td>').join('') + '<td>' + esc(T(tk(r, ci(R.sat)))) + '</td></tr>'; }
    h += '</table></div>';
    // penjalaran ke hilir
    const P = R.prop; h += '<div class="sub kecil">' + esc(T('Penjalaran gelombang runtuh ke hilir')) + '</div><div class="tabel-geser"><table class="t17 grid-r"><tr>' + [...P.kol].map((L) => '<th>' + esc(T(tk(P.kepala, ci(L)))) + '</th>').join('') + '</tr>';
    for (let r = P.r0; r <= P.r1; r++) if (tk(r, 0) !== '') h += '<tr>' + [...P.kol].map((L) => '<td>' + fA(v(r, L)) + '</td>').join('') + '</tr>';
    h += '</table></div>';
    // peta genangan
    const ket = tk(103, 0); h += '<div class="sub kecil">' + esc(TF('Peta genangan runtuh ({0})', R.judulGambar)) + '</div><img class="peta-runtuh" src="img/' + R.gambar + '" alt="' + esc(TF('Peta genangan runtuh ({0})', R.judulGambar)) + '"><p class="kecil">' + esc(T(ket)) + '</p>';
    // kerangka RTD dan batasan
    const rtd = []; for (let r = 92; r <= 99; r++) if (tk(r, 0)) rtd.push('<li>' + esc(T(tk(r, 0).replace(/^\d+\.\s*/, ''))) + '</li>');
    if (rtd.length) h += '<details><summary>' + esc(T(tk(90, 0).replace(/^E\.\s*/, ''))) + '</summary><p class="kecil">' + esc(T(tk(91, 0))) + '</p><ol class="kecil">' + rtd.join('') + '</ol></details>';
    const lain = []; for (const re of [/^Data debit/, /^Verifikasi HEC-HMS/, /^Gempa$/, /^Tanah$/, /^Sedimen$/, /^Ruang banjir$/]) { const r = (g0 || []).findIndex((x) => x && re.test(String(x[0] || ''))); if (r >= 0 && g0[r][1]) lain.push('<li><b>' + esc(T(String(g0[r][0]))) + ':</b> ' + esc(T(String(g0[r][1]))) + '</li>'); }
    if (lain.length) h += '<details><summary>' + esc(T('Analisis pelengkap lain (kalibrasi, gempa, tanah, sedimen, ruang banjir)')) + '</summary><ul class="kecil">' + lain.join('') + '</ul></details>';
    const bat = (g.find((x) => x && /^Batasan:/.test(String(x[0] || ''))) || [])[0]; if (bat) h += '<p class="kecil">' + esc(T(String(bat))) + '</p>';
    h += '<p class="kecil">' + esc(T('Sumber: Excel pelengkap ujian, lembar 06_KERUNTUHAN (rumus hidup) dan 00_RINGKASAN.')) + '</p>';
    $('runtuhIsi').innerHTML = h; box.hidden = false;
  }
  function isiReduksi() {
    const box = $('kotakReduksi'); if (!box) return; const b = st.b, g = window.WB[S06]; if (b && b.jenis === 'mangrove') { box.hidden = true; return; } $('redA').hidden = true; $('redB').hidden = true; $('redKetA').textContent = ''; $('redKetB').textContent = ''; if (!g || !b) { box.hidden = true; return; }
    const R = REVISI[b.id] || {}, nm = T(b.nama), titik = T(TITIK[b.das] || ''); let h = '';
    const lok = [], hil = []; let tahapR = '';
    if (R.red) { let kala = '';
      for (let r = 1; r <= g.length; r++) { const A = String((g[r - 1] || [])[0] || ''); const m = /^Reduksi per bangunan (Q\d+)$/.exec(A); if (m) { kala = m[1]; continue; } if (!kala || ![].concat(R.red).some((p) => A.startsWith(p))) continue;
        const I = num(selL(S06, r, 3)), O = num(selL(S06, r, 4)), F = num(selL(S06, r, 6)), G2 = num(selL(S06, r, 7));
        if (isFinite(I) && isFinite(O) && I > 0) lok.push([kala, fmt(I, 1), fmt(O, 1), fmt(I - O, 1), pctR(I - O, I)]);
        if (isFinite(F) && isFinite(G2)) hil.push([kala, fmt(F, 1), fmt(G2, 1), fmt(F - G2, 1), pctR(F - G2, F)]); }
    } else if (R.bertahap) { let kala = '';
      for (let r = 1; r <= g.length; r++) { const A = String((g[r - 1] || [])[0] || ''); const m = /^(Latuppa|Battang) (Q\d+)$/.exec(A); if (m) { kala = m[2]; continue; } if (!kala || !A.startsWith(R.bertahap)) continue;
        const Q = num(selL(S06, r, 2)), dQ = num(selL(S06, r, 3)); tahapR = A; if (isFinite(Q) && isFinite(dQ)) hil.push([kala, fmt(Q + dQ, 1), fmt(Q, 1), fmt(dQ, 1), pctR(dQ, Q + dQ)]); }
    }
    if (!lok.length && b.jenis === 'bendungan' && window.WB['03_BENDUNGAN']) { // bendungan tanpa baris 6D (H 10): debit masuk dan keluar dari Excel desain akhir lembar 03
      const kode = ((R.lembar || []).find((x) => x[0] === '03_BENDUNGAN') || [])[1], c = KOL03[kode], g3 = window.WB['03_BENDUNGAN'];
      if (c) for (const k of ['Q2', 'Q25', 'Q50', 'Q100']) { const rI = g3.findIndex((x) => x && x[0] === k + ': debit masuk'), rO = g3.findIndex((x) => x && x[0] === k + ': debit keluar'); if (rI < 0 || rO < 0) continue; const I = num(book.A('03_BENDUNGAN', c + (rI + 1))), O = num(book.A('03_BENDUNGAN', c + (rO + 1))); if (isFinite(I) && isFinite(O)) lok.push([k, fmt(I, 1), fmt(O, 1), fmt(I - O, 1), pctR(I - O, I)]); }
      if (lok.length) lok.src = 'Sumber: Excel desain akhir lembar 03 (penelusuran banjir lewat pelimpah dan lubang).';
    }
    if (b.kolamBd) { for (const k of kalaKolamBd()) { const sB = seriKolamBd(k); if (sB) { const d = Math.abs(sB.Ipk - sB.Opk) < 0.05 ? 0 : sB.Ipk - sB.Opk; lok.push([k, fmt(sB.Ipk, 1), fmt(sB.Opk, 1), fmt(d, 1), pctR(d, sB.Ipk)]); } }
      const Vb = nBd(/^Tampungan banjir terpakai Q100/); if (lok.length) lok.src = T('Sumber: Excel desain lembar 02 langkah 13 (penelusuran banjir Modified Puls kolam Bd, tiap 5 menit).') + (isFinite(Vb) ? ' ' + TF('Reduksinya kecil karena tampungan banjir di atas mercu pada Q100 hanya {0} m³, jauh lebih kecil dari volume banjir yang lewat.', fmt(Vb, 0)) : ''); }
    const t6 = (b.jenis === 'sabo' || b.jenis === 'bendung') && !R.red && !R.bertahap ? '' : tabel6F(b, st.kala[b.id] || (st.ser && st.ser.kunci) || 'Q25'); if (t6) h += t6; // sabo dan bendung irigasi tetap kalimat (tidak mereduksi)
    else if (lok.length) h += '<div class="sub kecil">' + esc(TF('Reduksi di lokasi {0}', nm)) + '</div>' + tabelRed(['Kala ulang', 'Debit masuk (m³/s)', 'Debit keluar (m³/s)', 'Reduksi (m³/s)', 'Reduksi (%)'], lok) + '<p class="kecil sumber">' + esc(T(lok.src || 'Sumber: Excel desain akhir lembar 06 langkah 6D.')) + '</p>';
    if (hil.length && R.red) { const paket = kalimat06(new RegExp('Paket ' + b.das + ':.*?\\.(?=\\s|$)'));
      h += '<div class="sub kecil">' + esc(TF('Sumbangan {0} di titik kontrol hilir ({1})', nm, titik)) + '</div>' + tabelRed(['Kala ulang', 'Sebelum: paket lengkap tanpa bangunan ini (m³/s)', 'Sesudah: paket lengkap (m³/s)', 'Pengurangan (m³/s)', 'Pengurangan (%)'], hil) + '<p class="kecil sumber">' + esc(T('Sumber: Excel desain akhir lembar 06 langkah 6D (dampak marginal).')) + (paket ? ' ' + esc(T(paket)) : '') + '</p>'; }
    else if (hil.length) h += '<div class="sub kecil">' + esc(TF('Sumbangan {0} di titik kontrol hilir ({1})', nm, titik)) + '</div>' + tabelRed(['Kala ulang', 'Sebelum bangunan ini ditambahkan (m³/s)', 'Sesudah ditambahkan (m³/s)', 'Pengurangan (m³/s)', 'Pengurangan (%)'], hil) + '<p class="kecil sumber">' + esc(TF('Sumber: Excel desain akhir lembar 06 langkah 6B dan 6C, skenario bertahap {0}.', T(tahapR))) + '</p>';
    const tanggul = b.jenis === 'tanggul', kap = [];
    if (tanggul) { const c = KAP_KOL[b.das]; for (let r = 1; r <= g.length; r++) { const A = String((g[r - 1] || [])[0] || ''); if (/^Kapasitas (alur eksisting|normalisasi|tanggul)/.test(A)) { const v = num(selL(S06, r, c)); if (isFinite(v)) kap.push([A, fmt(v, 1)]); } if (/^LANGKAH 6B/.test(A)) break; }
      if (kap.length) h += '<div class="sub kecil">' + esc(TF('Kapasitas alur hilir {0}', b.das)) + '</div><p class="kecil">' + esc(T('Normalisasi dan tanggul tidak mengurangi debit banjir; keduanya menaikkan kapasitas alur sehingga banjir tertampung tanpa meluap.')) + (b.id === 'TL' ? ' ' + esc(T(kalimat06(/Mangrove tidak mengubah debit[^.]*\./))) : '') + '</p>' + tabelRed(['Uraian', 'Kapasitas (m³/s)'], kap) + '<p class="kecil sumber">' + esc(T('Sumber: Excel desain akhir lembar 06 langkah 6A.')) + '</p>'; }
    if (b.das === 'Boting') { let r0 = -1; for (let r = 1; r <= g.length; r++) if (/^LANGKAH 6E/.test(String((g[r - 1] || [])[0] || ''))) { r0 = r; break; }
      if (r0 > 0) { let rk = -1; for (let r = r0; r <= g.length; r++) if (String((g[r - 1] || [])[0] || '') === 'Kala ulang') { rk = r; break; }
        if (rk > 0) { const kep = (g[rk - 1] || []).filter((v) => v !== null && v !== ''), rows = []; for (let r = rk + 1; r <= g.length; r++) { const A = String((g[r - 1] || [])[0] || ''); if (!/^Q\d+$/.test(A)) break; rows.push([A, ...kep.slice(1).map((_, i) => { const v = num(selL(S06, r, i + 2)); return isFinite(v) ? fmt(v, Math.abs(v) >= 100 ? 0 : 1) : ''; })]); }
          if (rows.length) h += '<div class="sub kecil">' + esc(T('Checkdam dan sumur resapan Boting')) + '</div><p class="kecil">' + esc(T(String(selL(S06, r0 + 1, 1) || ''))) + '</p>' + tabelRed(kep, rows) + '<p class="kecil sumber">' + esc(T('Sumber: Excel desain akhir lembar 06 langkah 6E.')) + '</p>'; } } }
    if (!h && (b.jenis === 'sabo' || b.jenis === 'bendung')) { const k = kalimat06(/Sabo dan bendung irigasi[^()]*\([^)]*\)\./); if (k) h += '<p>' + esc(T(k)) + '</p><p class="kecil sumber">' + esc(T('Sumber: Excel desain akhir lembar 06 langkah 6D.')) + '</p>'; }
    if (h && b.jenis === 'checkdam') { // angka reduksi checkdam = gabungan checkdam + sumur resapan (06 langkah 6D/6E); bagian sumur dari lembar 17 langkah 7
      const S17 = '17_ANALISIS_TAMBAHAN', g17 = window.WB[S17] || [], c17 = { Latuppa: 2, Battang: 3, Boting: 4 }[b.das]; const v17 = (re) => { const r = g17.findIndex((x) => x && re.test(String(x[0] || ''))); return r >= 0 ? num(book.get(S17, r, c17)) : NaN; };
      const ns = v17(/^Jumlah sumur resapan/), Vs = v17(/^Tampungan total sumur/), Vc = v17(/^Tampungan total checkdam/), Qs = v17(/^Laju resap total sumur/), Q25 = v17(/^Q25 tanpa checkdam dan sumur/);
      if (isFinite(Vs) && isFinite(Vc)) h += '<p class="kecil catatan-cd">' + esc(TF('Angka reduksi di atas adalah gabungan checkdam dan sumur resapan (Excel desain akhir lembar 06: "Checkdam + sumur resapan"). Bagian sumur sangat kecil: {0} sumur menampung {1} m³ dari total {2} m³, dan laju resapnya {3} m³/s ({4} % dari Q25). Sumur resapan berfungsi untuk konservasi air, bukan pengendali puncak banjir (lembar 17 langkah 7).', fmt(ns, 0), fmt(Vs, 0), fmt(Vs + Vc, 0), fmt(Qs, 4), fmt(100 * Qs / Q25, 4))) + '</p>'; }
    box.hidden = !h; $('redIsi').innerHTML = h; if (!h) return;
    // grafik A: hidrograf di lokasi untuk besar banjir yang dipilih
    const S = st.ser, kk = st.kala[b.id] || S.kunci || 'Q25', kb = document.querySelector('#pilihKala button.aktif b'), kalaT = kb ? kb.textContent : ''; let A = null;
    if (b.jenis === 'floodway' && b.fwR) { const F = seriPenuhFw(kk); if (F) A = { t: F.t, ser: [{ nama: T('debit sungai di inlet, sebelum floodway'), v: F.Qs, warna: W_SEBELUM }, { nama: T('debit sungai sesudah inlet, sesudah floodway'), v: F.Qs.map((q, i) => Math.max(0, q - F.Q[i])), warna: W_SESUDAH }], ket: T('Sumber: Excel desain akhir DATA_FLOODWAY (deret 5 menit).') }; }
    else if (b.kolamBd) { const sB = seriKolamBd(kk); if (sB) { const t = sB.halus.I.map((_, i) => i * sB.dtMenit / 60); A = { t, ser: [{ nama: T('debit masuk kolam, sebelum bangunan'), v: sB.halus.I, warna: W_SEBELUM }, { nama: T('debit keluar di mercu bendung Bd, sesudah bangunan'), v: sB.halus.O, warna: W_SESUDAH }], ket: T('Sumber: Excel desain lembar 02 langkah 13 (deret 5 menit).') }; } }
    else if (b.jenis === 'bendungan' && b.seriR) { const P = seriPenuhR(b.seriR, kk); if (P) A = { t: P.t, ser: [{ nama: T('debit masuk, sebelum bangunan'), v: P.I, warna: W_SEBELUM }, { nama: T('debit keluar, sesudah bangunan'), v: P.O, warna: W_SESUDAH }], ket: T('Sumber: Excel desain akhir DATA_PENELUSURAN (deret 5 menit).') }; }
    if (A) { $('redA').hidden = false; $('redJudulA').textContent = TF('Hidrograf di lokasi bangunan: {0} (ikut tombol besar banjir di atas)', kalaT); pasangGrafikRed('grafikRedA', 'redTipA', 'redLegA', 'redKetA', A); }
    // grafik B: hidrograf banjir 25 tahunan di titik kontrol hilir, sebelum dan sesudah bangunan ini ditambahkan
    const th = TAHAP_H[b.id], kAda = kalaHidro(), kB = kAda.includes(kk) ? kk : 'Q25', KB = KALA.find((x) => x.k === kB), kbT = (KB ? T(KB.teks) : kB).toLowerCase();
    if (th && window.WB[SH]) { const s0 = seriHidro(th[0], kB), s1 = seriHidro(th[1], kB);
      if (s0 && s1) { const B = { t: s0.t, ser: [], garis: [] }; const eks = EKS_H[b.das]; const seriHidro2 = (n) => seriHidro(n, kB);
        if (tanggul) { if (b.das === 'Boting') B.ser.push({ nama: T(th[0]), v: s0.v, warna: W_SEBELUM }); else B.ser.push({ nama: TF('eksisting tanpa bangunan ({0})', T(th[0])), v: s0.v, warna: W_SEBELUM }, { nama: TF('paket lengkap ({0})', T(th[1])), v: s1.v, warna: W_SESUDAH }); const c = KAP_KOL[b.das];
          for (let r = 1; r <= g.length; r++) { const A2 = String((g[r - 1] || [])[0] || ''); const v = num(selL(S06, r, c)); if (A2 === 'Kapasitas alur eksisting') B.garis.push({ nama: T('kapasitas alur eksisting'), v, warna: '#6a4ce2' }); if (/^Kapasitas normalisasi \+ tanggul/.test(A2)) B.garis.push({ nama: T('kapasitas normalisasi + tanggul'), v, warna: '#00866e' }); } }
        else { if (eks && th[0] !== eks) { const se = seriHidro2(eks); if (se) B.ser.push({ nama: TF('eksisting tanpa bangunan ({0})', T(eks)), v: se.v, warna: W_EKS, putus: true }); }
          B.ser.push({ nama: b.das === 'Boting' ? T(th[0]) : TF('sebelum bangunan ini ({0})', T(th[0])), v: s0.v, warna: W_SEBELUM }, { nama: b.das === 'Boting' ? T(th[1]) : TF('sesudah bangunan ini ({0})', T(th[1])), v: s1.v, warna: W_SESUDAH }); }
        $('redB').hidden = false; $('redJudulB').textContent = TF(tanggul ? 'Hidrograf {1} di titik kontrol hilir ({0}) dibanding kapasitas alur' : b.das === 'Boting' ? 'Hidrograf {1} di {0}: tanpa dan dengan checkdam' : 'Hidrograf {1} di titik kontrol hilir ({0}): tahap penambahan bangunan', titik, kbT) + ' ' + T('(ikut tombol besar banjir di atas)');
        B.ket = (th[2] ? TF('Tahap ini menambahkan {0} sekaligus.', T(th[2])) + ' ' : '') + (b.das === 'Boting' ? (kB === 'Q25' ? T(kalimat06(/^Deret Q25 Boting.*$/)) : TF('Sumber: Excel desain akhir DATA_HIDROGRAF_KALA ({0}, deret 5 menit dari HEC-HMS 4.14 di simpul J Boting Muara).', kB)) : kB === 'Q25' ? T('Sumber: Excel desain akhir DATA_HIDROGRAF (deret 5 menit, skenario bertahap lembar 06 langkah 6B dan 6C).') : TF('Sumber: Excel desain akhir DATA_HIDROGRAF_KALA ({0}, deret 5 menit, skenario bertahap lembar 06 langkah 6B dan 6C).', kB))
          + (kB !== kk && /^Q\d+$|^PMF$/.test(kk) ? ' ' + TF('Deret {0} tidak tersedia di Excel (skenario kombinasi dihitung untuk {1}), jadi yang ditampilkan {2}.', kk, kAda.join(', '), kB) : '');
        pasangGrafikRed('grafikRedB', 'redTipB', 'redLegB', 'redKetB', B); } }
  }
  // ---------- Lama sampai tampungan penuh sedimen (Excel desain akhir 09_SEDIMEN_PENUH langkah 9B, deret DATA_SEDIMEN_TAHUNAN) ----------
  const S09S = '09_SEDIMEN_PENUH', SST = 'DATA_SEDIMEN_TAHUNAN', KODE_SED = { KBd: 'Bd' };
  const sed = { th: 10, main: false, jam: null, d: null };
  function dataSedimen(b) {
    const g = window.WB[S09S], gt = window.WB[SST]; if (!g || !gt || !b) return null; const kode = KODE_SED[b.id] || b.id;
    const iH = g.findIndex((x) => x && x[0] === 'Kode' && x[1] === 'Bangunan'); if (iH < 0) return null; const kep = g[iH].map((v) => String(v == null ? '' : v));
    let r = -1; for (let i = iH + 1; i < g.length; i++) { const k = g[i] && g[i][0]; if (k === null || k === undefined || k === '') break; if (String(k) === kode) { r = i; break; } } if (r < 0) return null;
    const kol = (re) => kep.findIndex((t) => re.test(t)), v = (c) => (c < 0 ? NaN : num(book.get(S09S, r, c))), tx = (c) => (c < 0 ? '' : String(book.get(S09S, r, c) == null ? '' : book.get(S09S, r, c)));
    const kt = (gt[0] || []).map((x) => String(x == null ? '' : x)), cV = kt.indexOf(kode + ' endapan (m³)'), cHt = kt.indexOf(kode + ' tinggi endapan (m)'); if (cV < 0 || cHt < 0) return null;
    const th = [], V = [], Hh = []; for (let i = 1; i < gt.length; i++) { const t = num(book.get(SST, i, 0)); if (!isFinite(t)) continue; th.push(t); V.push(num(book.get(SST, i, cV)) || 0); Hh.push(num(book.get(SST, i, cHt)) || 0); }
    const cTp = kol(/^T penuh simulasi/), tp = book.get(S09S, r, cTp);
    return { kode, r, kep, nama: tx(1), jenis: tx(2), C: v(kol(/^Tampungan sedimen C/)), H: v(kol(/^Tinggi tampungan di as/)), m: v(kol(/^Eksponen bentuk/)), Vd: v(kol(/^Endapan tahun pertama/)),
      Tsemua: v(kol(/^T semua tertahan/)), Tawal: v(kol(/^T awal/)), Tpenuh: num(tp), TpenuhTeks: typeof tp === 'string' ? tp : '', h10: v(kol(/^Tinggi endapan 10/)), h25: v(kol(/^Tinggi endapan 25/)), h50: v(kol(/^Tinggi endapan 50/)),
      pel: tx(kol(/^Pemeliharaan/)), sumber: tx(kol(/^Sumber/)), th, V, Hh, kol };
  }
  const Tk = (s) => (LANG !== 'en' || !s ? s : KAMUS()[String(s).trim()] !== undefined ? T(s) : String(s).split(/(?<=\.)\s+/).map((x) => T(x)).join(' ')); // kalimat utuh dulu, lalu per kalimat
  function isiSedimen() {
    const box = $('kotakSedimen'); if (!box) return; const D = dataSedimen(st.b); if (sed.id !== (st.b && st.b.id)) { sedBerhenti(); sed.th = 10; sed.id = st.b && st.b.id; } sed.d = D; box.hidden = !D; if (!D) { sedBerhenti(); return; }
    const g = window.WB[S09S], i9 = g.findIndex((x) => x && /^LANGKAH 9B/.test(String(x[0] || ''))), ket = i9 >= 0 ? String(g[i9 + 1] && g[i9 + 1][0] || '') : '';
    $('sedKet').innerHTML = ''; $('sedKet').hidden = true; void ket; // kalimat rumus 9B ada di Cara analisis
    const tMax = D.th[D.th.length - 1] || 300, el = $('sedTahun'); el.max = String(tMax); if (!(sed.th <= tMax)) sed.th = 10; el.value = String(sed.th);
    const f2 = (x, d) => (isFinite(x) ? fmt(x, d) : '–'), baris = [];
    const tambah = (re, nilai, sat) => { const c = D.kol(re); if (c < 0) return; baris.push('<tr><td>' + rumus(T(D.kep[c].replace(/\s*\([^)]*\)\s*$/, ''))) + '</td><td class="nilai">' + nilai + '</td><td class="satuan">' + esc(sat) + '</td></tr>'); };
    tambah(/^Tampungan sedimen C/, f2(D.C, 0), 'm³'); tambah(/^Tinggi tampungan di as/, f2(D.H, 2), 'm'); tambah(/^Endapan tahun pertama/, f2(D.Vd, 0), T('m³/th'));
    tambah(/^T semua tertahan/, f2(D.Tsemua, 1), T('tahun')); tambah(/^T awal/, f2(D.Tawal, 1), T('tahun'));
    tambah(/^T penuh simulasi/, '<b>' + (D.TpenuhTeks ? esc(T(D.TpenuhTeks)) : f2(D.Tpenuh, 0)) + '</b>', T('tahun'));
    tambah(/^Tinggi endapan 10/, f2(D.h10, 2), 'm'); tambah(/^Tinggi endapan 25/, f2(D.h25, 2), 'm'); tambah(/^Tinggi endapan 50/, f2(D.h50, 2), 'm');
    let h = '<table class="t17">' + baris.join('') + '</table>';
    if (D.pel) h += '<p class="kecil"><b>' + esc(T('Pemeliharaan')) + ':</b> ' + rumus(Tk(D.pel)) + '</p>';
    if (D.sumber) h += '<p class="kecil sumber">' + esc(T('Sumber')) + ': ' + rumus(T(D.sumber)) + '. ' + esc(T('Excel desain akhir lembar 09_SEDIMEN_PENUH langkah 9B dan deret DATA_SEDIMEN_TAHUNAN.')) + '</p>';
    $('sedIsi').innerHTML = h; gambarSedimen();
  }
  function sedBerhenti() { sed.main = false; if (sed.jam) cancelAnimationFrame(sed.jam); sed.jam = null; const bt = $('sedPutar'); if (bt) bt.textContent = T('▶ Putar tahun'); }
  function sedNilai(D, t) { const n = D.th.length; if (!n) return { V: 0, h: 0 }; const i = Math.max(0, Math.min(n - 1, t)), i0 = Math.floor(i), i1 = Math.min(n - 1, i0 + 1), f = i - i0; return { V: D.V[i0] + (D.V[i1] - D.V[i0]) * f, h: D.Hh[i0] + (D.Hh[i1] - D.Hh[i0]) * f }; }
  function gambarSedimen() {
    const D = sed.d, cv = $('kanvasSed'); if (!D || !cv || cv.offsetParent === null) return; const dpr = window.devicePixelRatio || 1, W = cv.clientWidth, Hc = cv.clientHeight; if (!W || !Hc) return;
    if (cv.width !== Math.round(W * dpr) || cv.height !== Math.round(Hc * dpr)) { cv.width = Math.round(W * dpr); cv.height = Math.round(Hc * dpr); }
    const c = cv.getContext('2d'); c.setTransform(dpr, 0, 0, dpr, 0, 0); c.clearRect(0, 0, W, Hc);
    const t = sed.th, nv = sedNilai(D, t), H = D.H > 0 ? D.H : 1, rata = /kolam/.test(D.jenis), pct = D.C > 0 ? Math.min(1, nv.V / D.C) : 0;
    // panel atas: potongan memanjang skematik (hulu kiri, bangunan kanan)
    const pl = 48, pr = 16, pt = 30, hp = Math.round(Hc * 0.6), X = (x) => pl + x * (W - pl - pr), zMin = -0.12 * H, zMax = 1.25 * H, Z = (z) => pt + (zMax - z) / (zMax - zMin) * (hp - pt);
    c.fillStyle = '#eef5fb'; c.fillRect(pl, pt, W - pl - pr, hp - pt);
    const dasar = (x) => (rata ? 0 : H * (1 - x)), xs = []; for (let k = 0; k <= 100; k++) xs.push(k / 100);
    const muka = (x) => (rata ? nv.h : nv.h + 0.5 * H * (1 - x)); // muka endapan landai ½ kemiringan dasar
    // air tampungan sampai mercu
    c.beginPath(); xs.forEach((x, k) => (k ? c.lineTo(X(x), Z(Math.max(dasar(x), Math.min(H, H)))) : c.moveTo(X(x), Z(H)))); c.lineTo(X(1), Z(H)); for (let k = xs.length - 1; k >= 0; k--) c.lineTo(X(xs[k]), Z(dasar(xs[k]))); c.closePath(); c.fillStyle = 'rgba(64,140,210,.35)'; c.fill();
    // endapan
    if (nv.h > 1e-4) { c.beginPath(); let mulai = false; for (const x of xs) { const zs = Math.min(muka(x), Math.max(H, dasar(x))), zb = dasar(x); if (zs <= zb) continue; if (!mulai) { c.moveTo(X(x), Z(zb)); mulai = true; } c.lineTo(X(x), Z(zs)); } c.lineTo(X(1), Z(dasar(1))); c.closePath(); c.fillStyle = '#d8b26e'; c.fill(); c.strokeStyle = '#8b5a2b'; c.lineWidth = 1.2; c.stroke(); }
    // dasar asli dan tanah
    c.beginPath(); xs.forEach((x, k) => (k ? c.lineTo(X(x), Z(dasar(x))) : c.moveTo(X(x), Z(dasar(x))))); c.lineTo(X(1), Z(zMin)); c.lineTo(X(0), Z(zMin)); c.closePath(); c.fillStyle = '#8b6b4a'; c.fill();
    // bangunan dan garis mercu
    c.fillStyle = '#5b6168'; c.fillRect(X(1) - 7, Z(H * 1.12), 9, Z(zMin) - Z(H * 1.12));
    c.setLineDash([6, 4]); c.strokeStyle = '#1565c0'; c.lineWidth = 1.2; c.beginPath(); c.moveTo(X(0), Z(H)); c.lineTo(X(1) - 8, Z(H)); c.stroke(); c.setLineDash([]);
    const tulis = (s2, x, y, al, w, uk) => { c.font = '600 ' + (uk || 11) + 'px Segoe UI, Arial'; c.textAlign = al || 'left'; c.lineWidth = 3; c.lineJoin = 'round'; c.strokeStyle = w === '#fff' ? 'rgba(60,40,20,.85)' : 'rgba(255,255,255,.92)'; c.strokeText(s2, x, y); c.fillStyle = w || '#1d2733'; c.fillText(s2, x, y); };
    tulis(T(rata ? 'mercu / muka air normal' : 'mercu (puncak tampungan)'), X(0.03), Z(H) - 5, 'left', '#1565c0'); tulis(T('bangunan'), X(1) - 12, Z(zMin) - 4, 'right', '#fff', 10);
    tulis(T('← hulu'), X(0.01), hp - 4, 'left', '#fff', 10);
    if (nv.h > 0.02) { const xL = 0.86; tulis(TF('tinggi endapan di as {0} m', fmt(nv.h, 2)), X(xL), Z(nv.h) + (Z(nv.h) - Z(H) < 22 ? 16 : -6), 'right', '#6d4c1d'); }
    tulis(TF('Tahun ke {0}: endapan {1} m³ ({2} % tampungan)', fmt(t, 0), fmt(nv.V, 0), fmt(100 * pct, 0)), pl, 18, 'left', '#1d2733', 12);
    c.fillStyle = '#4a5663'; c.font = '10px Segoe UI, Arial'; c.textAlign = 'right'; const lk = niceStep((zMax - zMin) / 4); for (let z = Math.ceil(zMin / lk) * lk; z <= zMax; z += lk) c.fillText(fmt(Math.abs(z) < lk * 1e-6 ? 0 : z, lk < 1 ? 1 : 0), pl - 5, Z(z) + 3);
    c.save(); c.translate(11, (pt + hp) / 2); c.rotate(-Math.PI / 2); c.textAlign = 'center'; c.fillText(T('m di atas dasar di as'), 0, 0); c.restore();
    // panel bawah: tinggi endapan di as terhadap tahun
    const gt0 = hp + 26, gb = Hc - 22, tMax = D.th[D.th.length - 1] || 300, GX = (x) => pl + x / tMax * (W - pl - pr), GY = (z) => gb - z / (H * 1.1) * (gb - gt0);
    c.strokeStyle = '#c9d2db'; c.lineWidth = 1; c.beginPath(); c.moveTo(pl, gt0); c.lineTo(pl, gb); c.lineTo(W - pr, gb); c.stroke();
    c.setLineDash([4, 3]); c.strokeStyle = '#1565c0'; c.beginPath(); c.moveTo(pl, GY(H)); c.lineTo(W - pr, GY(H)); c.stroke(); c.setLineDash([]);
    c.strokeStyle = '#8b5a2b'; c.lineWidth = 2; c.beginPath(); D.th.forEach((x, k) => (k ? c.lineTo(GX(x), GY(D.Hh[k])) : c.moveTo(GX(x), GY(D.Hh[k])))); c.stroke();
    c.fillStyle = '#8b5a2b'; c.beginPath(); c.arc(GX(t), GY(nv.h), 4, 0, 7); c.fill(); c.strokeStyle = 'rgba(29,39,51,.35)'; c.beginPath(); c.moveTo(GX(t), gt0); c.lineTo(GX(t), gb); c.stroke();
    c.fillStyle = '#4a5663'; c.font = '10px Segoe UI, Arial'; c.textAlign = 'center'; const lt = niceStep(tMax / 6); for (let x = 0; x <= tMax + 1e-9; x += lt) c.fillText(fmt(x, 0), GX(x), gb + 12);
    c.textAlign = 'right'; c.fillText('0', pl - 5, GY(0) + 3); c.fillText(fmt(H, H < 10 ? 1 : 0), pl - 5, GY(H) + 3); c.textAlign = 'left'; tulis(T('tinggi endapan di as (m) terhadap tahun ke'), pl + 4, gt0 - 6, 'left', '#55606b', 10);
    if (isFinite(D.Tpenuh)) { c.setLineDash([2, 3]); c.strokeStyle = '#b42318'; c.beginPath(); c.moveTo(GX(D.Tpenuh), gt0); c.lineTo(GX(D.Tpenuh), gb); c.stroke(); c.setLineDash([]); tulis(TF('penuh tahun ke {0}', fmt(D.Tpenuh, 0)), Math.min(GX(D.Tpenuh) + 5, W - pr - 90), gb - 8, 'left', '#b42318', 10); }
    $('sedBaca').textContent = TF('Tahun ke {0}: {1} % penuh, tinggi endapan di as {2} m dari {3} m', fmt(t, 0), fmt(100 * pct, 0), fmt(nv.h, 2), fmt(H, 2));
  }
  $('sedTahun').addEventListener('input', (e) => { sedBerhenti(); sed.th = +e.target.value; gambarSedimen(); });
  $('sedPutar').addEventListener('click', () => { if (sed.main) { sedBerhenti(); return; } const D = sed.d; if (!D) return; const tMax = D.th[D.th.length - 1] || 300, tUj = isFinite(D.Tpenuh) ? Math.min(tMax, Math.max(20, Math.ceil(D.Tpenuh * 1.15))) : tMax;
    if (sed.th >= tUj - 0.5) sed.th = 0; sed.main = true; $('sedPutar').textContent = T('❚❚ Jeda'); let t0 = null;
    const langkah = (ts) => { if (!sed.main) return; if (t0 === null) t0 = ts; const dt = Math.min(0.1, (ts - t0) / 1000); t0 = ts; sed.th = Math.min(tUj, sed.th + dt * tUj / 8 * (st.laju || 1)); $('sedTahun').value = String(Math.round(sed.th)); gambarSedimen(); if (sed.th >= tUj) { sedBerhenti(); return; } sed.jam = requestAnimationFrame(langkah); };
    sed.jam = requestAnimationFrame(langkah); });
  window.addEventListener('resize', () => gambarSedimen());
  function seriPenuhR(kode, kk) { // DATA_PENELUSURAN tiap 5 menit tanpa dicuplik (puncak sama dengan tabel Excel 03 dan 06)
    if (!seriRevisi(kode, kk)) return null; const rows = indeksSR[kode + '|' + (kk === 'PMF' ? 'QPMF' : kk)]; const t = [], I = [], O = [];
    for (const r of rows) { const j = num(book.get(SR, r, 2)); if (!isFinite(j)) continue; t.push(j); I.push(num(book.get(SR, r, 3)) || 0); O.push(num(book.get(SR, r, 8)) || 0); } return t.length > 2 ? { t, I, O } : null;
  }
  function seriPenuhFw(kk) { // DATA_FLOODWAY tiap 5 menit: debit cabang Latuppa di inlet dan debit pipa
    if (!seriFwRevisi(kk)) return null; const rows = indeksSF[kk]; const t = [], Qs = [], Q = [];
    for (const r of rows) { const j = num(book.get(SF, r, 1)); if (!isFinite(j)) continue; t.push(j); Qs.push(num(book.get(SF, r, 3)) || 0); Q.push(num(book.get(SF, r, 5)) || 0); } return t.length > 2 ? { t, Qs, Q } : null;
  }
  function tulisRed(c, t, x, y, al, w) { c.font = '600 11px Segoe UI, Arial'; c.textAlign = al || 'left'; c.lineWidth = 3; c.lineJoin = 'round'; c.strokeStyle = 'rgba(255,255,255,.95)'; c.strokeText(t, x, y); c.fillStyle = w || '#1d2733'; c.fillText(t, x, y); }
  function pasangGrafikRed(idC, idTip, idLeg, idKet, D) {
    const cv = $(idC); cv._D = D; cv._tip = $(idTip);
    $(idLeg).innerHTML = D.ser.map((s) => '<span><i class="' + (s.putus ? 'putus' : 'garis') + '" style="' + (s.putus ? 'border-top-color:' + s.warna : 'background:' + s.warna) + '"></i>' + esc(s.nama) + '</span>').join('') + (D.garis || []).map((g) => '<span><i class="putus" style="border-top-color:' + g.warna + '"></i>' + esc(g.nama) + '</span>').join('');
    const ut = D.ser.filter((s) => !s.putus); let ket = '';
    if (ut.length >= 2) { const pk = (v) => { let im = 0; v.forEach((x, i) => { if (x > v[im]) im = i; }); return im; }; const i0 = pk(ut[0].v), i1 = pk(ut[1].v), q0 = ut[0].v[i0], q1 = ut[1].v[i1], tun = Math.round((D.t[i1] - D.t[i0]) * 60);
      ket = (q0 - q1 < 0.005 * q0 ? TF('Puncak hampir tidak berubah: {0} m³/s menjadi {1} m³/s.', fmt(q0, 1), fmt(q1, 1)) : TF('Puncak {0} m³/s menjadi {1} m³/s: berkurang {2} m³/s ({3}).', fmt(q0, 1), fmt(q1, 1), fmt(q0 - q1, 1), pctR(q0 - q1, q0))) + (tun >= 5 ? ' ' + TF('Puncak tertunda {0} menit.', tun) : ''); }
    $(idKet).textContent = (ket + (D.ket ? ' ' + D.ket : '')).trim();
    if (!cv._ada) { cv._ada = true; cv.addEventListener('mousemove', (e) => { const r = cv.getBoundingClientRect(); gambarRed(cv, e.clientX - r.left); }); cv.addEventListener('mouseleave', () => { cv._tip.hidden = true; gambarRed(cv); }); }
    cv._tip.hidden = true; gambarRed(cv);
  }
  function gambarRed(cv, mx) {
    const D = cv._D; if (!D || cv.offsetParent === null) return; const dpr = window.devicePixelRatio || 1, W = cv.clientWidth, H = cv.clientHeight; if (!W || !H) return;
    if (cv.width !== Math.round(W * dpr) || cv.height !== Math.round(H * dpr)) { cv.width = Math.round(W * dpr); cv.height = Math.round(H * dpr); }
    const c = cv.getContext('2d'); c.setTransform(dpr, 0, 0, dpr, 0, 0); c.clearRect(0, 0, W, H);
    const pad = { l: 54, r: 14, t: 12, b: 26 };
    let pk = 0; D.ser.forEach((s) => s.v.forEach((v) => { if (v > pk) pk = v; })); let iE = 0; D.ser.forEach((s) => s.v.forEach((v, i) => { if (v > 0.02 * pk && i > iE) iE = i; }));
    const tA = D.t[0], tB = Math.min(D.t[D.t.length - 1], Math.max(6, Math.ceil((D.t[iE] + 1) / 2) * 2)); // sampai banjir surut (di bawah 2 % puncak), dibulatkan ke 2 jam
    let ym = pk; (D.garis || []).forEach((gg) => { if (gg.v > ym && gg.v < 2.5 * pk) ym = gg.v; }); ym = (ym || 1) * 1.12;
    const X = (t) => pad.l + (t - tA) / (tB - tA) * (W - pad.l - pad.r), Y = (v) => H - pad.b - v / ym * (H - pad.t - pad.b);
    c.font = '11px Segoe UI, Arial'; c.fillStyle = '#4a5663'; c.textAlign = 'right'; const lk = niceStep(ym / 4);
    for (let v = 0; v <= ym + 1e-9; v += lk) { c.strokeStyle = '#eef1f4'; c.lineWidth = 1; c.beginPath(); c.moveTo(pad.l, Y(v)); c.lineTo(W - pad.r, Y(v)); c.stroke(); c.fillStyle = '#4a5663'; c.fillText(fmt(v, lk < 1 ? 1 : 0), pad.l - 6, Y(v) + 4); }
    const lt = tB - tA > 12 ? 4 : tB - tA > 6 ? 2 : 1; c.textAlign = 'center'; for (let t = Math.ceil(tA / lt) * lt; t <= tB + 1e-9; t += lt) c.fillText(fmt(t, 0) + (LANG === 'en' ? ' h' : ' jam'), Math.min(W - 18, Math.max(pad.l + 10, X(t))), H - 8);
    c.save(); c.translate(12, (pad.t + H - pad.b) / 2); c.rotate(-Math.PI / 2); c.textAlign = 'center'; c.fillText(T('debit (m³/s)'), 0, 0); c.restore();
    c.strokeStyle = '#9aa4ae'; c.lineWidth = 1; c.beginPath(); c.moveTo(pad.l, pad.t); c.lineTo(pad.l, H - pad.b); c.lineTo(W - pad.r, H - pad.b); c.stroke();
    (D.garis || []).forEach((gg) => { if (!(gg.v < ym)) return; c.save(); c.setLineDash([6, 4]); c.strokeStyle = gg.warna; c.lineWidth = 1.5; c.beginPath(); c.moveTo(pad.l, Y(gg.v)); c.lineTo(W - pad.r, Y(gg.v)); c.stroke(); c.restore(); tulisRed(c, gg.nama + ' ' + fmt(gg.v, 0) + ' m³/s', W - pad.r - 4, Y(gg.v) - 5, 'right', gg.warna); });
    c.save(); c.beginPath(); c.rect(pad.l, 0, W - pad.l - pad.r, H); c.clip();
    D.ser.forEach((s) => { c.beginPath(); s.v.forEach((v, i) => { const x = X(D.t[i]); i ? c.lineTo(x, Y(v)) : c.moveTo(x, Y(v)); }); c.strokeStyle = s.warna; c.lineWidth = s.putus ? 1.5 : 2; c.setLineDash(s.putus ? [5, 4] : []); c.stroke(); c.setLineDash([]); });
    c.restore();
    const lab = []; D.ser.forEach((s) => { if (s.putus) return; let im = 0; s.v.forEach((v, i) => { if (v > s.v[im]) im = i; }); if (D.t[im] > tB) return; const x = X(D.t[im]), y = Y(s.v[im]); c.beginPath(); c.arc(x, y, 5.5, 0, 7); c.fillStyle = '#fff'; c.fill(); c.beginPath(); c.arc(x, y, 4, 0, 7); c.fillStyle = s.warna; c.fill(); lab.push({ x, y, t: TF('puncak {0} m³/s', fmt(s.v[im], 1)) }); });
    lab.sort((a, b2) => a.y - b2.y); const ada = []; c.font = '600 11px Segoe UI, Arial';
    lab.forEach((L) => { const w = c.measureText(L.t).width; let lx = L.x + 9, ly = L.y - 7; if (lx + w > W - pad.r) lx = L.x - 9 - w; if (ly < pad.t + 10) ly = L.y + 16; for (const o of ada) if (Math.abs(ly - o.y) < 14 && lx < o.x + o.w + 4 && lx + w + 4 > o.x) ly = o.y + 15; ada.push({ x: lx, y: ly, w }); tulisRed(c, L.t, lx, ly, 'left', '#1d2733'); });
    const tip = cv._tip; if (mx === undefined || mx < pad.l || mx > W - pad.r) { if (tip) tip.hidden = true; return; }
    const tm = tA + (mx - pad.l) / (W - pad.l - pad.r) * (tB - tA); let i = 0; for (let k = 1; k < D.t.length; k++) if (Math.abs(D.t[k] - tm) < Math.abs(D.t[i] - tm)) i = k;
    const xi = X(D.t[i]); c.strokeStyle = 'rgba(29,39,51,.45)'; c.lineWidth = 1; c.beginPath(); c.moveTo(xi, pad.t); c.lineTo(xi, H - pad.b); c.stroke();
    D.ser.forEach((s) => { c.beginPath(); c.arc(xi, Y(s.v[i]), 4.5, 0, 7); c.fillStyle = '#fff'; c.fill(); c.beginPath(); c.arc(xi, Y(s.v[i]), 3, 0, 7); c.fillStyle = s.warna; c.fill(); });
    const jm = Math.floor(D.t[i] + 1e-9), mn = Math.round((D.t[i] - jm) * 60);
    tip.innerHTML = '<b>' + esc(TF('jam {0}:{1}', jm, String(mn).padStart(2, '0'))) + '</b>' + D.ser.map((s) => '<div><span style="display:inline-block;width:10px;height:3px;background:' + s.warna + ';vertical-align:middle;margin-right:5px"></span>' + esc(s.nama) + ': <b>' + fmt(s.v[i], 1) + '</b> m³/s</div>').join('');
    tip.hidden = false; const tw = tip.offsetWidth; tip.style.left = (xi + 14 + tw < W ? xi + 14 : Math.max(0, xi - 14 - tw)) + 'px'; tip.style.top = (pad.t + 2) + 'px';
  }
  function isiRevisi() {
    const wadah = $('kotakLainWadah'); if (!wadah) return; let box = $('kotakRevisi');
    if (!box) { box = document.createElement('div'); box.className = 'kotak-dalam tambahan'; box.id = 'kotakRevisi'; box.hidden = true; wadah.insertBefore(box, wadah.firstChild);
      box.addEventListener('change', (e) => { const t = e.target; if (!t.classList.contains('isian-r')) return; const v = parseFloat(t.value); if (!isFinite(v)) return; book.set(t.dataset.s, +t.dataset.r - 1, +t.dataset.c - 1, v); sibuk('Menghitung ulang…', () => { segar(); isiRevisi(); }); }); }
    const R = window.WBR && REVISI[st.b.id]; if (!R) { box.hidden = true; return; }
    let h = ''; // tabel reduksi pindah ke kotak Reduksi debit di bawah grafik (isiReduksi)
    for (const [S, kol] of R.lembar || []) { const t = tabelRevisi(S, kol); if (t) h += '<div class="sub kecil">' + esc(T(JUDUL_R[S] || S)) + '</div>' + t; }
    box.hidden = !h; if (!h) return;
    box.innerHTML = '<div class="sub">' + esc(T('Analisis desain akhir')) + '</div><p class="kecil">' + esc(T('Angka dari Excel desain akhir, pendamping Excel desain. Kotak isian kuning boleh diubah dan tabel di bawahnya langsung dihitung ulang.')) + '</p>' + h;
  }
  const JUDUL_R = { '01_FLOODWAY_BARU': 'Floodway Sungai Latuppa (lembar 01)', '02_KOLAM_INLET': 'Kolam inlet floodway (lembar 02)', '03_BENDUNGAN': 'Bendungan: banjir lewat pelimpah, lubang tanpa pintu untuk air baku (lembar 03)', '03B_NERACA_AIR_WADUK': 'Neraca air waduk bulanan 2006 sampai 2022 dan keandalan air baku (lembar 03B)', '04_DINDING_MANGROVE': 'Dinding mangrove saluran keluar muara Latuppa (lembar 04)', '05_TANAMAN': 'Kerapatan tanam mangrove, bambu dan vetiver (lembar 05)' };
  // ---------- Tanggul di bangunan ini: tinggi tebing eksisting, tinggi tanggul, posisi (Excel 10 langkah G, satu tabel semua tanggul) ----------
  const TANGGUL_G = { TL: /^Tanggul setinggi jalan (Latuppa|Mawa Songka|Ratona)/, TB: /^Tanggul setinggi jalan Battang/, TT: /^Tanggul setinggi jalan Boting/, BGU: /^Tanggul genangan bendung gerak BG hulu/, BGD: /^Tanggul genangan bendung gerak BG hilir/,
    K1: /^Tanggul keliling Kolam 1/, K2: /^Tanggul keliling Kolam 2/, KB: /^Tanggul keliling Kolam Battang/, Bd: /^Tanggul kolam Bd/, Bc: /^Tanggul hulu bendung Bc/ };
  function isiTanggulG() {
    const wadah = $('kotakLainWadah'); if (!wadah) return; let box = $('kotakTanggulG');
    if (!box) { box = document.createElement('div'); box.className = 'kotak-dalam tambahan'; box.id = 'kotakTanggulG'; box.hidden = true; wadah.insertBefore(box, wadah.firstChild); }
    const re = TANGGUL_G[st.b.id], sh = '10_TANGGUL', g = window.WB[sh] || []; if (!re) { box.hidden = true; return; }
    const iL = cariLangkah(sh, /Tanggul di semua bangunan/); let r0 = -1; for (let r = 0; r < g.length; r++) { const m = /^LANGKAH (\d+)/.exec(String((g[r] || [])[0] || '')); if (m && +m[1] === iL.n) { r0 = r; break; } }
    if (r0 < 0) { box.hidden = true; return; }
    const iH = g.findIndex((r, i) => i > r0 && r && r[0] === 'Tanggul atau bangunan'); if (iH < 0) { box.hidden = true; return; }
    const baris = []; for (let r = iH + 1; r < g.length; r++) { const a = String((g[r] || [])[0] || ''); if (!a || /^LANGKAH/.test(a)) break; if (re.test(a)) baris.push(r); }
    if (!baris.length) { box.hidden = true; return; }
    const kep = g[iH]; const kol = []; for (let c = 1; c < kep.length; c++) if (typeof kep[c] === 'string' && kep[c]) kol.push(c);
    const sel = (r, c) => { const v = book.get(sh, r, c); if (typeof v === 'number') return fmt(v, Math.abs(v) >= 1000 ? 0 : 2); return rumus(T(String(v == null ? '' : v))); };
    let h = '<div class="tabel-geser"><table class="t17 tanggul-g"><tr><th>' + T('Uraian') + '</th>' + baris.map((r) => '<th>' + esc(T(String(g[r][0]))) + '</th>').join('') + '</tr>';
    for (const c of kol) { if (/^Lembar asal/.test(kep[c])) continue; h += '<tr><td>' + esc(T(String(kep[c]))) + '</td>' + baris.map((r) => '<td class="' + (/^Keterangan/.test(kep[c]) ? 'kecil' : 'nilai') + '">' + sel(r, c) + '</td>').join('') + '</tr>'; }
    h += '</table></div>';
    box.innerHTML = '<div class="sub">' + T('Tanggul di bangunan ini: tinggi tebing eksisting, tinggi tanggul dan posisinya (lembar 10 langkah G)') + '</div><p class="kecil">' + rumus(T(String(g[r0 + 1] && g[r0 + 1][0] || ''))) + '</p>' + h + '<p class="kecil">' + T('Centang "Tampilkan ukuran" di atas gambar untuk melihat tinggi tebing eksisting dan tinggi tanggul langsung di potongan.') + '</p>';
    box.hidden = false;
  }
  // ---------- Muara: model 1D Saint-Venant tak tunak, Q25 bertemu pasang tertinggi, tanpa dan dengan sabuk mangrove (Excel 24 langkah 7 H) ----------
  const sv = { sungai: null, t: 0, main: false, raf: 0, penuh: false, tikus: null, data: {}, mode: 'banding' };
  // eksisting jingga putus putus, dengan mangrove hijau toska garis penuh (lolos uji buta warna, dan dibedakan juga oleh jenis garis)
  const SV_WARNA = { tanpa: '#e65100', dengan: '#00897b' };
  const SV_MODE = [['eksisting', 'Eksisting (tanpa mangrove)'], ['mangrove', 'Dengan mangrove'], ['banding', 'Bandingkan keduanya']];
  // sabuk mangrove di peta ikut pilihan: disembunyikan saat kondisi eksisting
  function aturMangrovePeta(tampil) { const g = lapisPeta && lapisPeta.mangrove; const c = $('petaMangrove'); if (c) c.checked = tampil; if (!g || !peta) return; if (tampil && !peta.hasLayer(g)) g.addTo(peta); if (!tampil && peta.hasLayer(g)) peta.removeLayer(g); }
  function bacaSv(sungai) {
    const sh = '24_MANGROVE', g = window.WB[sh] || []; const out = { sungai };
    for (const sk of ['tanpa', 'dengan']) {
      let r0 = -1, c0 = -1; const re = new RegExp('^Tabel SV ' + sungai + ' ' + sk + ' mangrove');
      for (let r = 0; r < g.length && r0 < 0; r++) { const row = g[r] || []; for (let c = 0; c < row.length; c++) if (typeof row[c] === 'string' && re.test(row[c])) { r0 = r; c0 = c; break; } }
      if (r0 < 0) return null;
      const kep = g[r0 + 1] || [], ts = []; for (let c = c0 + 2; c < kep.length; c++) { const v = angka(book.get(sh, r0 + 1, c)); if (!isFinite(v)) break; ts.push(v); }
      const S = [], Zb = [], Z = []; for (let r = r0 + 2; r < g.length; r++) { const sv0 = angka(book.get(sh, r, c0)); if (!isFinite(sv0)) break; S.push(sv0); Zb.push(angka(book.get(sh, r, c0 + 1))); const z = []; for (let k = 0; k < ts.length; k++) z.push(angka(book.get(sh, r, c0 + 2 + k))); Z.push(z); }
      out.ts = ts; out.s = S; out.zb = Zb; out[sk] = Z;
    }
    // ringkasan hasil model (kolom sungai dari kepala 'Uraian', 'Simbol', 'Latuppa', ...)
    const iK = g.findIndex((r) => r && r[0] === 'Uraian' && r.includes(sungai) && r.includes('Simbol') && /LANGKAH 7/.test(String((g[g.indexOf(r) - 1] || [])[0] || ''))); const kol = iK >= 0 ? g[iK].indexOf(sungai) : -1;
    const nilai = (re) => { if (kol < 0) return null; for (let r = iK; r < g.length; r++) if (re.test(String((g[r] || [])[0] || ''))) return book.get(sh, r, kol); return null; };
    out.Lp = [angka(nilai(/^Panjang pengaruh pasang ke hulu, tanpa/)), angka(nilai(/^Panjang pengaruh pasang ke hulu, dengan/))];
    out.zp = [angka(nilai(/^Muka air maksimum di garis pantai, tanpa/)), angka(nilai(/^Muka air maksimum di garis pantai, dengan/))];
    out.tg = [angka(nilai(/^Tunggang pasang pada 0 m dari pantai. tanpa/)), angka(nilai(/^Tunggang pasang pada 0 m dari pantai. dengan/))];
    out.nm = angka(nilai(/^Manning hutan mangrove/)); out.z0 = angka(nilai(/^Muka laut desain di mulut muara/));
    out.simpul = String(nilai(/^Kesimpulan model/) || ''); out.cek = String(nilai(/^Cek muka air maksimum di pantai/) || '');
    out.iP = -1; out.s.forEach((v, i) => { if (v >= 0) out.iP = i; }); // titik garis pantai seperti Excel: s terkecil yang ≥ 0
    return out;
  }
  function isiSvMuara() {
    const box = $('kotakMangrove'); if (!box || box.hidden) { putarSv(false); return; }
    let w = $('svMuara'); if (!w) { w = document.createElement('div'); w.id = 'svMuara'; box.insertBefore(w, box.querySelector('.isiLain'));
      w.innerHTML = '<div class="sub">' + T('Muka air muara saat banjir Q25 bertemu pasang tertinggi: kondisi eksisting (tanpa mangrove) dan dengan mangrove (model 1D Saint-Venant, langkah 7)') + '</div>' +
        '<div class="kendali-jaring kendali-sumur"><span class="pilih-kala" id="svMode"></span></div><div class="kendali-jaring kendali-sumur"><span class="pilih-kala" id="svSungai"></span><button id="svPutar" class="tombol-utama">▶ Putar</button><label>' + T('Kecepatan') + ' <select id="svLaju">' + [1, 2, 4, 8].map((v) => '<option value="' + v + '">' + v + '×</option>').join('') + '</select></label><label>' + T('Waktu dari pasang tertinggi') + ' <input type="range" id="svWaktu" min="0" max="12.25" step="0.05" value="0"> <b id="svT"></b></label><label><input type="checkbox" id="svPenuh"> ' + T('tampilkan 5 km penuh') + '</label></div>' +
        '<div class="kendali-jaring kendali-sumur"><span class="pilih-kala"><button id="svKePasang"><b>' + esc(T('Lompat ke pasang tertinggi')) + '</b></button><button id="svKeSurut"><b>' + esc(T('Lompat ke surut terendah')) + '</b></button></span></div>' +
        '<div class="gambar-bungkus"><canvas id="kanvasSv"></canvas></div><div class="gambar-bungkus"><canvas id="grafikSvPantai"></canvas></div><div class="cara-baca" id="svBaca"></div><div class="gambar-bungkus"><canvas id="petaSv"></canvas></div><p class="kecil" id="svKet"></p><div id="svSens"></div>';
      $('svPutar').onclick = () => putarSv(!sv.main); $('svLaju').value = String(sv.laju || 1); $('svLaju').onchange = (e) => { sv.laju = +e.target.value; }; $('svWaktu').oninput = () => { sv.t = +$('svWaktu').value; if (sv.main) putarSv(false); gambarSv(); };
      $('svPenuh').onchange = () => { sv.penuh = $('svPenuh').checked; gambarSv(); };
      $('svKePasang').onclick = () => { const D = sv.data[sv.sungai]; if (!D) return; putarSv(false); sv.t = svWaktuEkstrem(D, 'maks'); $('svWaktu').value = sv.t; gambarSv(); };
      $('svKeSurut').onclick = () => { const D = sv.data[sv.sungai]; if (!D) return; putarSv(false); sv.t = svWaktuEkstrem(D, 'min'); $('svWaktu').value = sv.t; gambarSv(); };
      const gp = $('grafikSvPantai'); gp.onmousemove = (e) => { const r2 = gp.getBoundingClientRect(); sv.tikusP = [e.clientX - r2.left, e.clientY - r2.top]; gambarGrafikSvPantai(); }; gp.onmouseleave = () => { sv.tikusP = null; gambarGrafikSvPantai(); };
      gp.onclick = (e) => { const g2 = sv.gp; if (!g2) return; const r2 = gp.getBoundingClientRect(), t = g2.tDari(e.clientX - r2.left); if (isFinite(t)) { putarSv(false); sv.t = t; $('svWaktu').value = t; gambarSv(); } };
      const kv = $('kanvasSv'); kv.onmousemove = (e) => { const r = kv.getBoundingClientRect(); sv.tikus = [e.clientX - r.left, e.clientY - r.top]; gambarSv(); }; kv.onmouseleave = () => { sv.tikus = null; gambarSv(); };
    }
    const ada = ['Latuppa', 'Battang', 'Boting'].filter((n) => { if (!sv.data[n]) sv.data[n] = bacaSv(n) || false; return !!sv.data[n]; }); w.hidden = !ada.length; if (!ada.length) return;
    if (!sv.sungai || !ada.includes(sv.sungai)) sv.sungai = st.b.das === 'Battang' && ada.includes('Battang') ? 'Battang' : ada[0];
    $('svSungai').innerHTML = ''; for (const n of ada) { const bt = document.createElement('button'); bt.innerHTML = '<b>' + esc(T('Muara')) + ' ' + esc(n) + '</b>'; if (n === sv.sungai) bt.classList.add('aktif'); bt.onclick = () => { sv.sungai = n; isiSvMuara(); }; $('svSungai').appendChild(bt); }
    $('svMode').innerHTML = ''; for (const [k, nm] of SV_MODE) { const bt = document.createElement('button'); bt.innerHTML = '<b>' + esc(T(nm)) + '</b>'; if (k === sv.mode) bt.classList.add('aktif'); bt.onclick = () => { sv.mode = k; aturMangrovePeta(k !== 'eksisting'); isiSvMuara(); }; $('svMode').appendChild(bt); }
    const D = sv.data[sv.sungai]; $('svWaktu').max = D.ts[D.ts.length - 1]; $('svPutar').textContent = T(sv.main ? '❚❚ Jeda' : '▶ Putar'); gambarSv(); isiSvSens();
  }
  function putarSv(ya) {
    sv.main = ya; const b2 = $('svPutar'); if (b2) b2.textContent = T(ya ? '❚❚ Jeda' : '▶ Putar'); cancelAnimationFrame(sv.raf); if (!ya) return;
    const D = sv.data[sv.sungai]; const tAkhir = D.ts[D.ts.length - 1]; let lalu = performance.now();
    const jalan = (kini) => { if (!sv.main || $('kotakMangrove').hidden) { sv.main = false; return; } const dt = Math.min(0.1, (kini - lalu) / 1000); lalu = kini; sv.t += dt * (sv.laju || 1); if (sv.t > tAkhir) sv.t = 0; $('svWaktu').value = sv.t; gambarSv(); sv.raf = requestAnimationFrame(jalan); };
    sv.raf = requestAnimationFrame(jalan);
  }
  function svPada(D, sk, i, t) { const ts = D.ts, z = D[sk][i]; if (t <= ts[0]) return z[0]; for (let k = 1; k < ts.length; k++) if (t <= ts[k]) { const f = (t - ts[k - 1]) / (ts[k] - ts[k - 1]); return z[k - 1] + (z[k] - z[k - 1]) * f; } return z[z.length - 1]; }
  function gambarSv() {
    const D = sv.data[sv.sungai]; if (!D) return; const cv = $('kanvasSv'); const W = cv.clientWidth, H = cv.clientHeight; if (!W) return; const pr = window.devicePixelRatio || 1;
    const x = siapKanvas(cv, W, H, pr);
    const Lp = Math.max(...D.Lp.filter(isFinite), 200), sMin = Math.min(...D.s), sMax = sv.penuh ? Math.max(...D.s) : Math.min(Math.max(...D.s), Math.max(600, Math.ceil((Lp * 1.6 + 200) / 100) * 100));
    const idx = D.s.map((v, i) => i).filter((i) => D.s[i] <= sMax + 1e-6); const t = sv.t, md = sv.mode, skA = md === 'mangrove' ? 'dengan' : 'tanpa'; // skA: kondisi untuk isian air dan rentang
    const zt = idx.map((i) => svPada(D, 'tanpa', i, t)), zd = idx.map((i) => svPada(D, 'dengan', i, t));
    let zLo = Math.min(...idx.map((i) => D.zb[i])) - 0.3, zHi = Math.max(...idx.map((i) => Math.max(...D.tanpa[i], ...D.dengan[i]))) + 0.4;
    const pad = { l: 52, r: 16, t: 34, b: 34 }; const X = (s0) => pad.l + (W - pad.l - pad.r) * (sMax - s0) / (sMax - sMin), Y = (z) => H - pad.b - (H - pad.t - pad.b) * (z - zLo) / (zHi - zLo);
    // latar, sabuk mangrove, laut
    const lang = x.createLinearGradient(0, 0, 0, H); lang.addColorStop(0, '#eef5fb'); lang.addColorStop(1, '#f8fafc'); x.fillStyle = lang; x.fillRect(0, 0, W, H);
    if (md !== 'eksisting') { x.fillStyle = 'rgba(67,160,71,.14)'; x.fillRect(X(0), pad.t, X(sMin) - X(0), H - pad.t - pad.b); }
    x.strokeStyle = '#e3e8ed'; x.lineWidth = 1; x.font = '11px Segoe UI, Arial'; x.fillStyle = '#4a5663'; x.textAlign = 'right'; const lz = niceStep((zHi - zLo) / 5);
    for (let z = Math.ceil(zLo / lz) * lz; z <= zHi; z += lz) { x.beginPath(); x.moveTo(pad.l, Y(z)); x.lineTo(W - pad.r, Y(z)); x.stroke(); x.fillText(fmt(Math.abs(z) < lz / 100 ? 0 : z, lz < 1 ? 1 : 0), pad.l - 6, Y(z) + 4); }
    x.textAlign = 'center'; const ls = niceStep((sMax - sMin) / 8); for (let s0 = Math.ceil(sMin / ls) * ls; s0 <= sMax; s0 += ls) x.fillText(fmt(s0, 0), X(s0), H - pad.b + 14);
    x.fillText(T('jarak dari garis pantai s (m), + ke darat'), (pad.l + W - pad.r) / 2, H - 4);
    x.save(); x.translate(13, (pad.t + H - pad.b) / 2); x.rotate(-Math.PI / 2); x.fillText(T('elevasi (m)'), 0, 0); x.restore();
    // selubung naik turun (pita), air, dasar
    const zA = skA === 'dengan' ? zd : zt;
    x.beginPath(); idx.forEach((i, k) => { const p0 = [X(D.s[i]), Y(Math.max(...D[skA][i]))]; k ? x.lineTo(...p0) : x.moveTo(...p0); }); for (let k = idx.length - 1; k >= 0; k--) x.lineTo(X(D.s[idx[k]]), Y(Math.min(...D[skA][idx[k]]))); x.closePath(); x.fillStyle = 'rgba(3,114,194,.12)'; x.fill();
    x.beginPath(); idx.forEach((i, k) => { const p0 = [X(D.s[i]), Y(Math.max(D.zb[i], zA[k]))]; k ? x.lineTo(...p0) : x.moveTo(...p0); }); for (let k = idx.length - 1; k >= 0; k--) x.lineTo(X(D.s[idx[k]]), Y(D.zb[idx[k]])); x.closePath(); x.fillStyle = 'rgba(3,114,194,.35)'; x.fill();
    x.beginPath(); idx.forEach((i, k) => { const p0 = [X(D.s[i]), Y(D.zb[i])]; k ? x.lineTo(...p0) : x.moveTo(...p0); }); x.lineTo(X(sMin), H - pad.b); x.lineTo(X(sMax), H - pad.b); x.closePath(); x.fillStyle = pola.tanah || WARNA.tanah; x.fill();
    const seri = md === 'eksisting' ? [['tanpa', zt]] : md === 'mangrove' ? [['dengan', zd]] : [['dengan', zd], ['tanpa', zt]];
    for (const [sk, z] of seri) { x.beginPath(); idx.forEach((i, k) => { const p0 = [X(D.s[i]), Y(z[k])]; k ? x.lineTo(...p0) : x.moveTo(...p0); }); x.strokeStyle = SV_WARNA[sk]; x.lineWidth = sk === 'tanpa' ? 2.5 : 2.2; if (sk === 'tanpa' && md === 'banding') x.setLineDash([7, 4]); x.stroke(); x.setLineDash([]); }
    // garis pantai, panjang pengaruh pasang
    const tulis = (s2, px, py, al, w2, tb) => { x.font = (tb ? '600 ' : '') + '12px Segoe UI, Arial'; x.textAlign = al || 'left'; x.lineWidth = 3.5; x.strokeStyle = 'rgba(255,255,255,.92)'; x.strokeText(s2, px, py); x.fillStyle = w2 || '#1d2733'; x.fillText(s2, px, py); };
    x.strokeStyle = '#37474f'; x.lineWidth = 1.2; x.beginPath(); x.moveTo(X(0), pad.t); x.lineTo(X(0), H - pad.b); x.stroke(); tulis(T('garis pantai'), X(0) - 4, pad.t + 14, 'right', '#37474f', true);
    { const lb = md === 'eksisting' ? T('pantai terbuka, belum ada mangrove') : TF('sabuk mangrove (n = {0})', fmt(D.nm, 2)); x.font = '600 12px Segoe UI, Arial'; const wl = x.measureText(lb).width, cx = (X(0) + X(sMin)) / 2; if (cx + wl / 2 <= W - pad.r - 2) tulis(lb, cx, pad.t + 30, 'center', md === 'eksisting' ? '#37474f' : '#1b5e20', true); else tulis(lb, W - pad.r - 4, pad.t + 30, 'right', md === 'eksisting' ? '#37474f' : '#1b5e20', true); }
    const iLp = md === 'mangrove' ? 1 : 0; if (isFinite(D.Lp[iLp]) && D.Lp[iLp] <= sMax) { x.strokeStyle = '#6a1b9a'; x.setLineDash([4, 4]); x.beginPath(); x.moveTo(X(D.Lp[iLp]), pad.t); x.lineTo(X(D.Lp[iLp]), H - pad.b); x.stroke(); x.setLineDash([]); const lbLp = TF('batas pengaruh pasang L_p = {0} m', fmt(D.Lp[iLp], 0)); x.font = '600 12px Segoe UI, Arial'; const wLp = x.measureText(lbLp).width, wGp = x.measureText(T('garis pantai')).width, kiri = X(D.Lp[iLp]) + 4 + wLp > X(0) - wGp - 10; // label L_p pindah ke kiri garisnya bila menabrak label garis pantai
      tulis(lbLp, kiri ? X(D.Lp[iLp]) - 4 : X(D.Lp[iLp]) + 4, pad.t + 14, kiri ? 'right' : 'left', '#6a1b9a', true); }
    tulis('← ' + T('ke darat (hulu)'), pad.l + 6, H - pad.b - 8, 'left', '#4a5663'); tulis(T('ke laut') + ' →', W - pad.r - 6, H - pad.b - 8, 'right', '#4a5663');
    // legenda (teks warna teks, tanda warna seri)
    const leg = md === 'eksisting' ? [[T('muka air eksisting (tanpa mangrove)'), SV_WARNA.tanpa, false]] : md === 'mangrove' ? [[T('muka air dengan mangrove'), SV_WARNA.dengan, false]] : [[T('eksisting (tanpa mangrove)'), SV_WARNA.tanpa, true], [T('dengan mangrove'), SV_WARNA.dengan, false]]; let lx = pad.l + 8;
    x.font = '12px Segoe UI, Arial'; for (const [nm2, w2, putus] of leg) { x.strokeStyle = w2; x.lineWidth = 2.5; if (putus) x.setLineDash([7, 4]); x.beginPath(); x.moveTo(lx, 18); x.lineTo(lx + 22, 18); x.stroke(); x.setLineDash([]); x.fillStyle = '#1d2733'; x.textAlign = 'left'; x.fillText(nm2, lx + 28, 22); lx += 40 + x.measureText(nm2).width; }
    x.fillStyle = 'rgba(3,114,194,.18)'; x.fillRect(lx, 12, 22, 10); x.fillStyle = '#1d2733'; x.fillText(T(skA === 'dengan' ? 'rentang naik turun dengan mangrove' : 'rentang naik turun eksisting'), lx + 28, 22);
    if (md === 'banding') { const m1 = Math.max(...idx.map((i, k) => Math.abs(zd[k] - zt[k]))); if (m1 < 0.05) tulis(T('kedua garis hampir berimpit (beda kurang dari 5 cm)'), W - pad.r - 6, pad.t + 46, 'right', '#4a5663'); }
    // tetikus
    if (sv.tikus && sv.tikus[0] > pad.l && sv.tikus[0] < W - pad.r) { const s0 = sMax - (sv.tikus[0] - pad.l) / (W - pad.l - pad.r) * (sMax - sMin); let k = 0; idx.forEach((i, kk) => { if (Math.abs(D.s[i] - s0) < Math.abs(D.s[idx[k]] - s0)) k = kk; }); const i = idx[k];
      x.strokeStyle = '#8a939c'; x.lineWidth = 1; x.beginPath(); x.moveTo(X(D.s[i]), pad.t); x.lineTo(X(D.s[i]), H - pad.b); x.stroke();
      for (const [z, w2] of seri.map(([sk, zz]) => [zz[k], SV_WARNA[sk]])) { x.fillStyle = w2; x.beginPath(); x.arc(X(D.s[i]), Y(z), 4, 0, 7); x.fill(); x.strokeStyle = '#fff'; x.lineWidth = 1.5; x.stroke(); }
      const baris = [TF('s = {0} m, dasar {1} m', fmt(D.s[i], 0), fmt(D.zb[i], 2)), md === 'eksisting' ? TF('muka air eksisting {0} m', fmt(zt[k], 3)) : md === 'mangrove' ? TF('muka air dengan mangrove {0} m', fmt(zd[k], 3)) : TF('eksisting {0} m, dengan mangrove {1} m (beda {2} m)', fmt(zt[k], 3), fmt(zd[k], 3), fmt(zd[k] - zt[k], 3))];
      x.font = '12px Segoe UI, Arial'; const w3 = Math.max(...baris.map((b3) => x.measureText(b3).width)) + 14, bx = Math.min(W - pad.r - w3, X(D.s[i]) + 10), by = pad.t + 40;
      x.fillStyle = 'rgba(255,255,255,.96)'; x.strokeStyle = '#c9d1d9'; x.fillRect(bx, by, w3, 40); x.strokeRect(bx, by, w3, 40); x.fillStyle = '#1d2733'; x.textAlign = 'left'; baris.forEach((b3, j) => x.fillText(b3, bx + 7, by + 16 + j * 17)); }
    $('svT').textContent = TF('{0} jam', fmt(t, 2));
    $('svKet').innerHTML = esc(TF('Muara {0}: muka air tertinggi di garis pantai {1} m pada kondisi eksisting (tanpa mangrove) dan {2} m dengan mangrove; tunggang pasang di garis pantai {3} m (eksisting) menjadi {4} m. Panjang pengaruh pasang ke hulu {5} m (eksisting) dan {6} m (dengan mangrove). Data tiap 15 menit dari Excel 24 Tabel SV, muka laut desain {7} m, t = 0 saat pasang tertinggi.', sv.sungai, fmt(D.zp[0], 2), fmt(D.zp[1], 2), fmt(D.tg[0], 2), fmt(D.tg[1], 2), fmt(D.Lp[0], 0), fmt(D.Lp[1], 0), fmt(D.z0, 2))) + (D.cek ? ' <b>' + esc(T('Excel')) + ': ' + esc(T(D.cek)) + '</b>' : '');
    gambarGrafikSvPantai(); isiCaraBacaSv(D);
    gambarPetaSv(D, idx, sMin, sMax, pad);
  }
  // waktu pasang tertinggi / surut terendah di garis pantai (kondisi eksisting; bila hanya mangrove yang tampil, kondisi mangrove)
  function svWaktuEkstrem(D, jenis) { const sk = sv.mode === 'mangrove' ? 'dengan' : 'tanpa', z = D[sk][D.iP]; let k = 0; z.forEach((v, i) => { if (jenis === 'maks' ? v > z[k] : v < z[k]) k = i; }); return D.ts[k]; }
  // grafik muka air di garis pantai terhadap waktu, eksisting vs dengan mangrove, dengan tunggang (maks − min) seperti Excel 24 Tabel SV-E
  function gambarGrafikSvPantai() {
    const D = sv.data[sv.sungai]; const cv = $('grafikSvPantai'); if (!D || !cv || D.iP < 0) return; const W = cv.clientWidth, H = cv.clientHeight; if (!W) return; const pr = window.devicePixelRatio || 1;
    const x = siapKanvas(cv, W, H, pr);
    const md = sv.mode, ts = D.ts, t1 = ts[ts.length - 1], seri = md === 'eksisting' ? ['tanpa'] : md === 'mangrove' ? ['dengan'] : ['tanpa', 'dengan'];
    const Z = { tanpa: D.tanpa[D.iP], dengan: D.dengan[D.iP] }; let lo = Infinity, hi = -Infinity; for (const sk of ['tanpa', 'dengan']) for (const v of Z[sk]) { lo = Math.min(lo, v); hi = Math.max(hi, v); }
    const rz = hi - lo || 1; lo -= rz * 0.12; hi += rz * 0.18;
    const pad = { l: 52, r: 190, t: 30, b: 34 }; const X = (t) => pad.l + (W - pad.l - pad.r) * t / t1, Y = (z) => H - pad.b - (H - pad.t - pad.b) * (z - lo) / (hi - lo);
    sv.gp = { tDari: (px) => Math.max(0, Math.min(t1, (px - pad.l) / (W - pad.l - pad.r) * t1)) };
    x.fillStyle = '#f8fafc'; x.fillRect(0, 0, W, H);
    x.strokeStyle = '#e3e8ed'; x.lineWidth = 1; x.font = '11px Segoe UI, Arial'; x.fillStyle = '#4a5663'; x.textAlign = 'right'; const lz = niceStep((hi - lo) / 5);
    for (let z = Math.ceil(lo / lz) * lz; z <= hi; z += lz) { x.beginPath(); x.moveTo(pad.l, Y(z)); x.lineTo(W - pad.r, Y(z)); x.stroke(); x.fillText(fmt(Math.abs(z) < lz / 100 ? 0 : z, lz < 0.1 ? 2 : 1), pad.l - 6, Y(z) + 4); }
    x.textAlign = 'center'; for (let t = 0; t <= t1 + 1e-9; t += 2) x.fillText(fmt(t, 0) + ' ' + T('jam'), X(t), H - pad.b + 14);
    x.fillText(T('waktu dari pasang tertinggi'), (pad.l + W - pad.r) / 2, H - 4);
    x.save(); x.translate(13, (pad.t + H - pad.b) / 2); x.rotate(-Math.PI / 2); x.fillText(T('elevasi (m)'), 0, 0); x.restore();
    x.fillStyle = '#1d2733'; x.font = '600 12px Segoe UI, Arial'; x.textAlign = 'left'; x.fillText(TF('Muka air di garis pantai (titik hitung s = {0} m) terhadap waktu', fmt(D.s[D.iP], 0)), pad.l, 18);
    for (const sk of seri) { x.beginPath(); ts.forEach((t, k) => { const p0 = [X(t), Y(Z[sk][k])]; k ? x.lineTo(...p0) : x.moveTo(...p0); }); x.strokeStyle = SV_WARNA[sk]; x.lineWidth = sk === 'tanpa' ? 2.5 : 2.2; if (sk === 'tanpa' && md === 'banding') x.setLineDash([7, 4]); x.stroke(); x.setLineDash([]); }
    // tunggang: kurung tegak maks–min di kanan, angka sama dengan Excel 24 (Tunggang pasang pada 0 m dari pantai)
    seri.forEach((sk, j) => { const z = Z[sk], zM = Math.max(...z), zm = Math.min(...z), bx = W - pad.r + 14 + j * 86;
      x.strokeStyle = SV_WARNA[sk]; x.lineWidth = 1.6; x.beginPath(); x.moveTo(bx - 4, Y(zM)); x.lineTo(bx + 4, Y(zM)); x.moveTo(bx, Y(zM)); x.lineTo(bx, Y(zm)); x.moveTo(bx - 4, Y(zm)); x.lineTo(bx + 4, Y(zm)); x.stroke();
      x.setLineDash([2, 3]); x.lineWidth = 1; x.beginPath(); x.moveTo(pad.l, Y(zM)); x.lineTo(bx - 4, Y(zM)); x.moveTo(pad.l, Y(zm)); x.lineTo(bx - 4, Y(zm)); x.globalAlpha = 0.45; x.stroke(); x.globalAlpha = 1; x.setLineDash([]);
      x.fillStyle = '#1d2733'; x.font = '11px Segoe UI, Arial'; x.textAlign = 'left'; const nm = T(sk === 'tanpa' ? 'eksisting' : 'mangrove'), ym = (Y(zM) + Y(zm)) / 2;
      x.fillText(nm, bx + 7, ym - 14); x.font = '600 11px Segoe UI, Arial'; x.fillText(T('tunggang'), bx + 7, ym); x.fillText(fmt(zM - zm, 2) + ' m', bx + 7, ym + 14); });
    // waktu tampil dan tetikus
    x.strokeStyle = '#1d2733'; x.lineWidth = 1.4; x.beginPath(); x.moveTo(X(sv.t), pad.t); x.lineTo(X(sv.t), H - pad.b); x.stroke();
    const tk = sv.tikusP && sv.tikusP[0] >= pad.l && sv.tikusP[0] <= W - pad.r ? sv.gp.tDari(sv.tikusP[0]) : sv.t; const zPada = (sk) => { const z = Z[sk]; let k = 1; while (k < ts.length - 1 && ts[k] < tk) k++; const f = (tk - ts[k - 1]) / (ts[k] - ts[k - 1] || 1); return z[k - 1] + (z[k] - z[k - 1]) * Math.max(0, Math.min(1, f)); };
    if (sv.tikusP) { x.strokeStyle = '#8a939c'; x.lineWidth = 1; x.beginPath(); x.moveTo(X(tk), pad.t); x.lineTo(X(tk), H - pad.b); x.stroke(); }
    for (const sk of seri) { x.fillStyle = SV_WARNA[sk]; x.beginPath(); x.arc(X(tk), Y(zPada(sk)), 4, 0, 7); x.fill(); x.strokeStyle = '#fff'; x.lineWidth = 1.5; x.stroke(); }
    { const baris = [TF('{0} jam', fmt(tk, 2))].concat(seri.map((sk) => TF(sk === 'tanpa' ? 'eksisting {0} m' : 'dengan mangrove {0} m', fmt(zPada(sk), 3)))); if (seri.length === 2) baris.push(TF('beda {0} m', fmt(zPada('dengan') - zPada('tanpa'), 3)));
      x.font = '12px Segoe UI, Arial'; const w3 = Math.max(...baris.map((b3) => x.measureText(b3).width)) + 14, h3 = 8 + baris.length * 16, bx = X(tk) + 10 + w3 > W - pad.r ? X(tk) - 10 - w3 : X(tk) + 10, by = pad.t + 4;
      x.fillStyle = 'rgba(255,255,255,.96)'; x.strokeStyle = '#c9d1d9'; x.fillRect(bx, by, w3, h3); x.strokeRect(bx, by, w3, h3); x.fillStyle = '#1d2733'; x.textAlign = 'left'; baris.forEach((b3, j) => x.fillText(b3, bx + 7, by + 16 + j * 16)); }
  }
  // keterangan cara membaca, angka dari Excel 24 Tabel SV (titik garis pantai) dan ringkasan langkah 7
  // uji sensitivitas lebar sabuk (Excel 24 langkah 8): grafik Δz terhadap lebar sabuk + hasil per sungai. Kolom biaya Excel tidak ditampilkan.
  const SENS_WARNA = ['#257de0', '#f47230', '#00b894', '#ec4647', '#6a4ce2']; // lolos validator palet (garis, terang); dua terakhir garis putus
  const desimalID = (t) => (LANG === 'en' ? t : String(t).replace(/(^|[^\d.])(-?0)\.(\d+)/g, '$1$2,$3').replace(/(\d)\.(\d{1,2})(?!\d)/g, '$1,$2')); // teks Excel bertitik desimal
  function bacaSvSens() {
    const sh = '24_MANGROVE', g = window.WB[sh]; if (!g) return null; const A = (i) => String((g[i] || [])[0] || ''), V = (i, c) => book.get(sh, i, c);
    const iG = g.findIndex((r, i) => /^Data grafik: Δz terhadap lebar sabuk/.test(A(i))); if (iG < 0) return null;
    const kep = g[iG + 1] || [], seri = []; for (let c = 1; c < kep.length && typeof kep[c] === 'string' && kep[c]; c++) seri.push({ nama: kep[c], c, y: [] });
    const B = []; for (let i = iG + 2; i < g.length; i++) { const x = num(V(i, 0)); if (!isFinite(x)) break; B.push(x); for (const q of seri) q.y.push(num(V(i, q.c))); }
    const iH = g.findIndex((r, i) => /^Hasil uji sensitivitas per sungai/.test(A(i))); const iU = g.findIndex((r, i) => i < iG && /^LANGKAH 8/.test(A(i)));
    const kol = (g[iU + 1] || []).map((v) => String(v || '')); const hasil = [];
    if (iH >= 0) for (let i = iH + 1; i < g.length && A(i); i++) hasil.push({ i, u: A(i), sat: String((g[i] || [])[kol.indexOf('Satuan')] || ''), v: (nm) => V(i, kol.indexOf(nm)) });
    return { B, seri, hasil, kol };
  }
  function isiSvSens() {
    const w = $('svSens'); if (!w) return; const S = bacaSvSens(); if (!S || S.B.length < 2) { w.innerHTML = ''; return; }
    const kunci = sv.sungai + '|' + LANG; if (w._k !== kunci) { w._k = kunci;
      const kes = S.hasil.find((r) => /^Kesimpulan/.test(r.u)), baris = S.hasil.filter((r) => r !== kes), sungai = ['Latuppa', 'Battang', 'Boting'].filter((n) => S.kol.includes(n));
      let h = '<div class="sub">' + T('Uji sensitivitas lebar sabuk mangrove (langkah 8)') + '</div><p class="kecil">' + T('Model yang sama dijalankan untuk lebar sabuk 270 m (rencana), 500, 750 dan 1.000 m. Di atas nol = muka air naik karena mangrove, di bawah nol = turun. Arahkan tetikus ke grafik untuk membaca angkanya.') + '</p>';
      h += '<div class="legenda-sens">' + S.seri.map((q, k) => '<span><i style="border-top:3px ' + (k >= 3 ? 'dashed' : 'solid') + ' ' + SENS_WARNA[k % SENS_WARNA.length] + '"></i>' + esc(T(q.nama)) + '</span>').join('') + '</div>';
      h += '<div class="gambar-bungkus"><canvas id="grafikSvSens"></canvas><div class="fem-tip" id="svSensTip" hidden></div></div>';
      h += '<div class="tabel-geser"><table class="sf-ringkas"><tr><th>' + T('Uraian') + '</th>' + sungai.map((n) => '<th>' + esc(n) + '</th>').join('') + '<th>' + T('Satuan') + '</th></tr>';
      for (const r of baris) h += '<tr><td>' + rumus(T(r.u)) + '</td>' + sungai.map((n) => { const v = r.v(n); return '<td>' + (typeof v === 'number' ? fmt(v, Math.abs(v) >= 10 ? 0 : 3) : esc(desimalID(T(String(v || ''))))) + '</td>'; }).join('') + '<td>' + esc(r.sat) + '</td></tr>';
      h += '</table></div>' + (kes ? '<p class="kecil"><b>' + esc(T('Kesimpulan')) + ' (' + esc(sv.sungai) + '):</b> ' + esc(desimalID(T(String(kes.v(sv.sungai) || '')))) + '</p>' : '');
      w.innerHTML = h; const cv = $('grafikSvSens'); cv.onmousemove = (e) => { const r = cv.getBoundingClientRect(); sv.sensTikus = [e.clientX - r.left, e.clientY - r.top]; gambarSvSens(S); }; cv.onmouseleave = () => { sv.sensTikus = null; gambarSvSens(S); };
    }
    gambarSvSens(S);
  }
  function gambarSvSens(S) {
    const cv = $('grafikSvSens'); if (!cv) return; const W = cv.clientWidth, H = cv.clientHeight || 260, pr = window.devicePixelRatio || 1; cv.width = W * pr; cv.height = H * pr;
    const x = cv.getContext('2d'); x.setTransform(pr, 0, 0, pr, 0, 0); x.clearRect(0, 0, W, H);
    const pad = { l: 52, r: 18, t: 14, b: 34 }, x0 = S.B[0], x1 = S.B[S.B.length - 1]; let y0 = 0, y1 = 0; for (const q of S.seri) for (const v of q.y) if (isFinite(v)) { y0 = Math.min(y0, v); y1 = Math.max(y1, v); }
    const sp = (y1 - y0) || 0.1; y0 -= 0.08 * sp; y1 += 0.08 * sp;
    const X = (v) => pad.l + (v - x0) / (x1 - x0) * (W - pad.l - pad.r), Y = (v) => pad.t + (y1 - v) / (y1 - y0) * (H - pad.t - pad.b);
    x.font = '11px Segoe UI, Arial'; x.fillStyle = '#5c6670'; x.strokeStyle = '#e6eaee'; x.lineWidth = 1;
    const lk = Math.pow(10, Math.floor(Math.log10(sp / 4))), st0 = [1, 2, 5, 10].map((k) => k * lk).find((k) => sp / k <= 6) || lk * 10;
    x.textAlign = 'right'; for (let v = Math.ceil(y0 / st0) * st0; v <= y1 + 1e-9; v += st0) { x.beginPath(); x.moveTo(pad.l, Y(v)); x.lineTo(W - pad.r, Y(v)); x.stroke(); x.fillText(fmt(Math.abs(v) < 1e-9 ? 0 : v, 2), pad.l - 6, Y(v) + 4); }
    x.strokeStyle = '#9aa4ad'; x.beginPath(); x.moveTo(pad.l, Y(0)); x.lineTo(W - pad.r, Y(0)); x.stroke();
    x.textAlign = 'center'; for (const b of S.B) x.fillText(fmt(b, 0), X(b), H - pad.b + 15); x.fillText(T('lebar sabuk mangrove B (m)'), (pad.l + W - pad.r) / 2, H - 4);
    x.save(); x.translate(12, (pad.t + H - pad.b) / 2); x.rotate(-Math.PI / 2); x.fillText(T('beda muka air Δz (m)'), 0, 0); x.restore();
    S.seri.forEach((q, k) => { const c = SENS_WARNA[k % SENS_WARNA.length]; x.strokeStyle = c; x.fillStyle = c; x.lineWidth = 2; x.setLineDash(k >= 3 ? [6, 4] : []); x.beginPath(); q.y.forEach((v, i) => (i ? x.lineTo(X(S.B[i]), Y(v)) : x.moveTo(X(S.B[i]), Y(v)))); x.stroke(); x.setLineDash([]);
      q.y.forEach((v, i) => { x.beginPath(); x.arc(X(S.B[i]), Y(v), 4, 0, 7); x.fillStyle = '#fff'; x.fill(); x.lineWidth = 2; x.stroke(); }); });
    // legenda di atas grafik (HTML); tanpa label ujung karena lima seri
    const tip = $('svSensTip'); if (!tip) return; const m = sv.sensTikus; if (!m || m[0] < pad.l - 10 || m[0] > W - pad.r + 10) { tip.hidden = true; return; }
    let iB = 0; S.B.forEach((b, i) => { if (Math.abs(X(b) - m[0]) < Math.abs(X(S.B[iB]) - m[0])) iB = i; });
    x.strokeStyle = 'rgba(56,66,76,.5)'; x.lineWidth = 1; x.beginPath(); x.moveTo(X(S.B[iB]), pad.t); x.lineTo(X(S.B[iB]), H - pad.b); x.stroke();
    tip.innerHTML = '<b>B = ' + fmt(S.B[iB], 0) + ' m</b><br>' + S.seri.map((q, k) => '<span style="color:' + SENS_WARNA[k] + '">■</span> ' + esc(T(q.nama)) + ': <b>' + (q.y[iB] >= 0 ? '+' : '') + fmt(q.y[iB], 3) + ' m</b>').join('<br>');
    tip.hidden = false; const tw = tip.offsetWidth, xc = X(S.B[iB]); tip.style.left = (xc + 12 + tw < W ? xc + 12 : Math.max(0, xc - 12 - tw)) + 'px'; tip.style.top = (pad.t + 4) + 'px'; // di sisi yang muat
  }
  function isiCaraBacaSv(D) {
    const el = $('svBaca'); if (!el || D.iP < 0) return; const kunci = sv.sungai + '|' + sv.mode + '|' + LANG; if (el._k === kunci) return; el._k = kunci;
    const zt = D.tanpa[D.iP], zd = D.dengan[D.iP]; let kM = 0, km = 0; zt.forEach((v, i) => { if (v > zt[kM]) kM = i; if (v < zt[km]) km = i; });
    const dM = zd[kM] - zt[kM], dm = zd[km] - zt[km], tg0 = Math.max(...zt) - Math.min(...zt), tg1 = Math.max(...zd) - Math.min(...zd);
    const li = [
      TF('Garis jingga putus putus = kondisi eksisting (tanpa mangrove), garis hijau = dengan mangrove. Di hulu batas pengaruh pasang (L_p = {0} m) kedua garis berimpit: muka air sungai di sana tidak terpengaruh pasang maupun mangrove.', fmt(D.Lp[0], 0)),
      TF('Di dekat pantai garis hijau sedikit lebih tinggi sepanjang waktu. Sabuk mangrove menghambat aliran ke dua arah: pasang yang masuk diredam, tetapi air banjir sungai yang keluar ke laut juga tertahan, sehingga air di belakangnya naik sedikit. Saat pasang tertinggi bedanya {0} m, saat surut terendah {1} m.', fmt(dM, 2), fmt(dm, 2)),
      TF('Akibatnya naik turun pasang (tunggang) di garis pantai mengecil dari {0} m menjadi {1} m, sedangkan muka air tertinggi naik dari {2} m menjadi {3} m.', fmt(tg0, 2), fmt(tg1, 2), fmt(Math.max(...zt), 2), fmt(Math.max(...zd), 2)) + (D.cek ? ' ' + TF('Cek Excel terhadap puncak tanggul muara: {0}.', T(D.cek)) : ''),
      T('Tombol Lompat ke pasang tertinggi dan Lompat ke surut terendah memindahkan waktu ke dua saat itu; grafik di bawah gambar memperlihatkan seluruh naik turun muka air di garis pantai.')];
    if (sv.mode !== 'banding') li.unshift(T('Gambar sedang menampilkan satu kondisi saja. Pilih Bandingkan keduanya untuk melihat garis eksisting dan garis mangrove bersamaan.'));
    el.innerHTML = '<b>' + esc(T('Cara membaca')) + '</b><ul>' + li.map((t) => '<li>' + esc(t) + '</li>').join('') + '</ul>';
  }
  // peta warna jarak × waktu: beda muka air (dengan − tanpa mangrove), divergen biru (lebih rendah) – abu (sama) – merah (lebih tinggi)
  function gambarPetaSv(D, idx, sMin, sMax, padA) {
    const cv = $('petaSv'); const W = cv.clientWidth, H = cv.clientHeight; if (!W) return; const pr = window.devicePixelRatio || 1;
    const x = siapKanvas(cv, W, H, pr);
    const pad = { l: padA.l, r: 90, t: 30, b: 34 }, ts = D.ts, t1 = ts[ts.length - 1]; const X = (s0) => pad.l + (W - pad.l - pad.r) * (sMax - s0) / (sMax - sMin), Y = (t) => pad.t + (H - pad.t - pad.b) * t / t1;
    const md = sv.mode, sk1 = md === 'mangrove' ? 'dengan' : 'tanpa';
    if (md !== 'banding') { // muka air satu kondisi: biru muda (rendah) ke biru tua (tinggi)
      let lo = Infinity, hi = -Infinity; for (const i of idx) for (let k = 0; k < ts.length; k++) { const z = D[sk1][i][k]; if (isFinite(z)) { lo = Math.min(lo, z); hi = Math.max(hi, z); } }
      const w1 = (z) => { const q = Math.max(0, Math.min(1, (z - lo) / Math.max(hi - lo, 1e-6))); const a = [227, 242, 253], b = [13, 59, 120]; return 'rgb(' + a.map((v, j) => Math.round(v + (b[j] - v) * q)).join(',') + ')'; };
      for (let n = 0; n < idx.length; n++) { const i = idx[n], s0 = D.s[i], sa = n > 0 ? (D.s[idx[n - 1]] + s0) / 2 : s0, sb = n < idx.length - 1 ? (D.s[idx[n + 1]] + s0) / 2 : s0;
        for (let k = 0; k < ts.length; k++) { const ta = k > 0 ? (ts[k - 1] + ts[k]) / 2 : 0, tb = k < ts.length - 1 ? (ts[k] + ts[k + 1]) / 2 : t1; x.fillStyle = w1(D[sk1][i][k]); x.fillRect(X(sa), Y(ta), X(sb) - X(sa) + 0.6, Y(tb) - Y(ta) + 0.6); } }
      x.strokeStyle = '#d84315'; x.lineWidth = 1.5; x.beginPath(); x.moveTo(pad.l, Y(sv.t)); x.lineTo(W - pad.r, Y(sv.t)); x.stroke();
      x.strokeStyle = '#1d2733'; x.lineWidth = 1; x.setLineDash([4, 3]); x.beginPath(); x.moveTo(X(0), pad.t); x.lineTo(X(0), H - pad.b); x.stroke(); x.setLineDash([]);
      x.fillStyle = '#1d2733'; x.font = '600 12px Segoe UI, Arial'; x.textAlign = 'left'; x.fillText(T(md === 'eksisting' ? 'Peta warna muara: muka air eksisting tanpa mangrove (m), jarak × waktu' : 'Peta warna muara: muka air dengan mangrove (m), jarak × waktu'), pad.l, 18);
      x.font = '11px Segoe UI, Arial'; x.fillStyle = '#4a5663'; x.textAlign = 'right'; for (let t = 0; t <= t1 + 1e-9; t += 2) x.fillText(fmt(t, 0) + ' ' + T('jam'), pad.l - 6, Y(t) + 4);
      x.textAlign = 'center'; const ls1 = niceStep((sMax - sMin) / 8); for (let s0 = Math.ceil(sMin / ls1) * ls1; s0 <= sMax; s0 += ls1) x.fillText(fmt(s0, 0), X(s0), H - pad.b + 14); x.fillText(T('jarak dari garis pantai s (m); garis putus = garis pantai, garis jingga = waktu yang ditampilkan'), (pad.l + W - pad.r) / 2, H - 4);
      const bx = W - pad.r + 22, bh = H - pad.t - pad.b; for (let j = 0; j < bh; j++) { x.fillStyle = w1(hi - (hi - lo) * j / bh); x.fillRect(bx, pad.t + j, 14, 1.2); }
      x.textAlign = 'left'; x.fillStyle = '#4a5663'; x.fillText(fmt(hi, 2), bx + 18, pad.t + 8); x.fillText(fmt(lo, 2), bx + 18, pad.t + bh); return;
    }
    let m = 0; for (const i of idx) for (let k = 0; k < ts.length; k++) { const d = D.dengan[i][k] - D.tanpa[i][k]; if (isFinite(d)) m = Math.max(m, Math.abs(d)); } m = Math.max(m, 0.005);
    const warna = (d) => { const f = Math.max(-1, Math.min(1, d / m)); const a = [140, 146, 152], b = f < 0 ? [21, 101, 192] : [198, 40, 40]; const q = Math.abs(f); return 'rgb(' + a.map((v, j) => Math.round(v + (b[j] - v) * q)).join(',') + ')'; };
    for (let n = 0; n < idx.length; n++) { const i = idx[n], s0 = D.s[i], sa = n > 0 ? (D.s[idx[n - 1]] + s0) / 2 : s0, sb = n < idx.length - 1 ? (D.s[idx[n + 1]] + s0) / 2 : s0;
      for (let k = 0; k < ts.length; k++) { const ta = k > 0 ? (ts[k - 1] + ts[k]) / 2 : 0, tb = k < ts.length - 1 ? (ts[k] + ts[k + 1]) / 2 : t1; x.fillStyle = warna(D.dengan[i][k] - D.tanpa[i][k]); x.fillRect(X(sa), Y(ta), X(sb) - X(sa) + 0.6, Y(tb) - Y(ta) + 0.6); } }
    x.strokeStyle = '#1d2733'; x.lineWidth = 1.5; x.beginPath(); x.moveTo(pad.l, Y(sv.t)); x.lineTo(W - pad.r, Y(sv.t)); x.stroke();
    x.strokeStyle = '#fff'; x.lineWidth = 1; x.setLineDash([4, 3]); x.beginPath(); x.moveTo(X(0), pad.t); x.lineTo(X(0), H - pad.b); x.stroke(); x.setLineDash([]);
    x.fillStyle = '#1d2733'; x.font = '600 12px Segoe UI, Arial'; x.textAlign = 'left'; x.fillText(T('Peta warna muara: beda muka air dengan mangrove − eksisting (m), jarak × waktu'), pad.l, 18);
    x.font = '11px Segoe UI, Arial'; x.fillStyle = '#4a5663'; x.textAlign = 'right'; for (let t = 0; t <= t1 + 1e-9; t += 2) x.fillText(fmt(t, 0) + ' ' + T('jam'), pad.l - 6, Y(t) + 4);
    x.textAlign = 'center'; const ls = niceStep((sMax - sMin) / 8); for (let s0 = Math.ceil(sMin / ls) * ls; s0 <= sMax; s0 += ls) x.fillText(fmt(s0, 0), X(s0), H - pad.b + 14); x.fillText(T('jarak dari garis pantai s (m); garis putih = garis pantai, garis hitam = waktu yang ditampilkan'), (pad.l + W - pad.r) / 2, H - 4);
    // skala warna
    const bx = W - pad.r + 22, bh = H - pad.t - pad.b; for (let j = 0; j < bh; j++) { x.fillStyle = warna(m * (1 - 2 * j / bh)); x.fillRect(bx, pad.t + j, 14, 1.2); }
    x.textAlign = 'left'; x.fillStyle = '#4a5663'; x.fillText('+' + fmt(m, 3), bx + 18, pad.t + 8); x.fillText('0', bx + 18, pad.t + bh / 2 + 4); x.fillText('−' + fmt(m, 3), bx + 18, pad.t + bh);
  }
  // ---------- FEM/FEA tumbukan batu (Excel 23_FEM_AIR_BATU) ----------
  // Excel memodelkan 5 bangunan wakil (tabel elemen 24 × 12 di kolom AD ke kanan). Bangunan lain yang sejenis memakai model wakilnya, dengan catatan.
  const S23 = '23_FEM_AIR_BATU';
  const FEM_TEPAT = { BDL21: 'Pelimpah Latuppa H 50 m', P1: 'Pelimpah P1 H 54 m', BA50: 'Pelimpah Bendungan Battang H 52 m', Bb: 'Bendung Bb', L2: 'Sabo L2', CD: 'Checkdam tipe', CDB: 'Checkdam tipe', CDT: 'Checkdam tipe', K1: 'Kolam 1 bendung keluar' };
  const FEM_WAKIL = { bendung: 'Bendung Bb', sabo: 'Sabo L2', checkdam: 'Checkdam tipe', bendungan: 'Pelimpah Latuppa H 50 m', kolam: 'Kolam 1 bendung keluar' };
  function femNama(b) { if (!window.WB[S23] || b.kolamBd) return null; if (FEM_TEPAT[b.id]) return FEM_TEPAT[b.id]; if (b.tipe === 'bendungGerak' || b.tipe === 'bendunganUrugan') return null; return FEM_WAKIL[b.jenis] || null; }
  function femBaris(lab, dari) { // nomor baris Excel: label kolom A yang sama persis, kalau tidak ada yang diawali teks itu
    const G = window.WB[S23]; let awal = 0;
    for (let i = dari || 0; i < G.length; i++) { const v = G[i] && G[i][0]; if (typeof v !== 'string') continue; if (v === lab) return i + 1; if (!awal && v.startsWith(lab)) awal = i + 1; }
    return awal;
  }
  function femKolom(nama) { const g = window.WB[S23][femBaris('Uraian') - 1] || []; const c = g.findIndex((v) => v === nama); return c >= 0 ? String.fromCharCode(65 + c) : null; }
  function femJenisDaftar() { // tabel jenis batu Sulawesi Selatan (kepala 'Jenis batu' lalu 'ρ_s ...')
    const G = window.WB[S23];
    for (let r = 0; r < 20; r++) { const g = G[r] || []; for (let c = 8; c < 29; c++) if (g[c] === 'Jenis batu' && typeof g[c + 1] === 'string' && /^ρ/.test(g[c + 1])) {
      const out = []; for (let k = r + 2; k < r + 40; k++) { const n = selL(S23, k, c + 1); if (!n) break; out.push({ nama: String(n), rho: num(selL(S23, k, c + 2)), E: num(selL(S23, k, c + 3)), sumber: String(selL(S23, k, c + 4) || '') }); }
      return out; } }
    return [];
  }
  // jaring FEM dari Excel lembar 23: elemen segitiga CST (no, n1..n3, x, y, dm, ..., K1σ1..K3σ3 kPa), simpul (no, x, y, muka, jepit),
  // titik muka hulu (j, x, y). x diukur dari ujung hilir bangunan, y dari fondasi. Jumlah elemen tiap bangunan berbeda: baca sampai 'no' kosong.
  function femJaringExcel(nama) {
    const G = window.WB[S23]; const cari = (uji) => { for (let r = 0; r < 12; r++) { const c = (G[r] || []).findIndex((v, i) => i >= 26 && typeof v === 'string' && uji(v)); if (c >= 0) return [r, c]; } return null; };
    const pe = cari((v) => v === nama || v.startsWith(nama + ':')); if (!pe) return null;
    const [rN, c0] = pe, kep = G[rN + 1] || []; const kol = (h) => { for (let c = c0; c < c0 + 44; c++) if (kep[c] === h) return c; return -1; };
    const ino = kol('no'), i1 = kol('n1'), i2 = kol('n2'), i3 = kol('n3'), ix = kol('x'), iy = kol('y'), idm = kol('dm'); if ([ino, i1, i2, i3, ix, iy].some((c) => c < 0)) return null;
    const E = []; for (let r = rN + 2; r < G.length; r++) { const no = num(book.get(S23, r, ino)); if (!isFinite(no)) break; E.push({ r, n: [i1, i2, i3].map((c) => num(book.get(S23, r, c))), x: num(book.get(S23, r, ix)), y: num(book.get(S23, r, iy)), dm: idm >= 0 ? num(book.get(S23, r, idm)) : NaN }); }
    const ps = cari((v) => v === 'SIMPUL ' + nama); if (!ps) return null; const kS = G[ps[0] + 1] || []; const cs = (h) => { for (let c = ps[1]; c < ps[1] + 6; c++) if (kS[c] === h) return c; return -1; };
    const P = {}; for (let r = ps[0] + 2; r < G.length; r++) { const no = num(book.get(S23, r, cs('no'))); if (!isFinite(no)) break; P[no] = [num(book.get(S23, r, cs('x'))), num(book.get(S23, r, cs('y')))]; }
    const pm = cari((v) => v === 'MUKA HULU ' + nama); const muka = [];
    if (pm) { const kM = G[pm[0] + 1] || []; let cx = -1, cy = -1; for (let c = pm[1]; c < pm[1] + 4; c++) { if (kM[c] === 'x' && cx < 0) cx = c; if (kM[c] === 'y' && cy < 0) cy = c; }
      if (cx >= 0 && cy >= 0) for (let r = pm[0] + 2; r < G.length; r++) { const x = num(book.get(S23, r, cx)), y = num(book.get(S23, r, cy)); if (!isFinite(x) || !isFinite(y)) break; muka.push([x, y]); } }
    muka.sort((p, q) => p[1] - q[1]);
    E.forEach((e) => { const T3 = e.n.map((k) => P[k]); e.ok = T3.every(Boolean); if (e.ok) e.A = Math.abs((T3[1][0] - T3[0][0]) * (T3[2][1] - T3[0][1]) - (T3[2][0] - T3[0][0]) * (T3[1][1] - T3[0][1])) / 2; });
    return { kol, E: E.filter((e) => e.ok), P, muka };
  }
  const hexRgb = (h) => [1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16));
  const FEM_BIRU = ['#efefef', '#9dc8f7', '#338ced', '#1b64be', '#0e3d7e'], FEM_MERAH = ['#efefef', '#f6b8b8', '#ec4647', '#b52a2b', '#7d1415'], FEM_URUT = ['#eef5fd', '#9dc8f7', '#338ced', '#1757ac', '#0e3d7e'];
  function rampa(R, t) { t = Math.max(0, Math.min(1, t)) * (R.length - 1); const i = Math.min(R.length - 2, Math.floor(t)), f = t - i, a = hexRgb(R[i]), b = hexRgb(R[i + 1]); return 'rgb(' + a.map((v, k) => Math.round(v + (b[k] - v) * f)).join(',') + ')'; }
  function femWarna(F) { // σ1: divergen biru (tekan) - abu (0) - merah (tarik); σ3: satu warna, makin gelap makin besar tekan
    if (F.sig === '1') { const m = F.vmaks || 1; return (v) => (v < 0 ? rampa(FEM_BIRU, -v / m) : rampa(FEM_MERAH, v / m)); }
    const m = F.vmaks || 1; return (v) => rampa(FEM_URUT, Math.max(0, -v) / m);
  }
  function isiFem() {
    const b = st.b, n = femNama(b); $('kotakFem').hidden = !n; $('kotakTanpaFem').hidden = !!n;
    if (!n) { st.femData = null; return; }
    const k = femKolom(n); const v = (lab, dari) => { const r = femBaris(lab, dari); return r ? num(book.A(S23, k + r)) : NaN; };
    const satuan = (lab) => { const r = femBaris(lab); return r ? String(selL(S23, r, 8) || '') : ''; };
    const jenis = String(book.A(S23, k + femBaris('Jenis batu')) || '');
    const D = v('Ukuran batu'), rho = v('Massa jenis batu'), labM = femBaris('Berat (massa) batu') ? 'Berat (massa) batu' : 'Massa batu dipakai', m = v(labM);
    const Hfem = v('Tinggi tubuh saat medan FEM') || v('Tinggi tubuh dari fondasi'), yb = v('Tinggi titik tumbukan'), xb = v('Koordinat titik tumbukan K2: x'); // titik tumbukan K2 dari Excel blok B
    $('femYLabel').hidden = !isFinite(yb);
    const yf0 = v('Tinggi kaki muka hulu'), Hm = v('Tinggi muka hulu (kaki'), yMin = isFinite(yf0) ? yf0 : 0, yMax = isFinite(yf0) && isFinite(Hm) ? yf0 + Hm : Hfem;
    if (isFinite(yb)) { const e = $('femY'); e.min = yMin; e.max = yMax; e.step = 'any'; e.value = yb; $('femYNilai').textContent = TF('{0} m dari fondasi', fmt(yb, 2)); } // berat batu selalu dari jenis × D³
    const daftar = femJenisDaftar(); const sel = $('femJenis');
    sel.innerHTML = daftar.map((d) => '<option value="' + esc(d.nama) + '">' + esc(T(d.nama)) + ' · ' + fmt(d.rho, 0) + ' kg/m³</option>').join('');
    sel.value = jenis; $('femD').value = D; $('femDNilai').textContent = fmt(D, 2) + ' m'; $('femBerat').textContent = TF('berat ± {0} kg', fmt(m, 0));
    $('femApa').innerHTML = rumus(String(teksL(S23, 2, 1)));
    const wakil = false; $('femWakil').hidden = true; // keterangan model wakil tidak ditampilkan
    if (wakil) $('femWakil').textContent = TF('Excel lembar 23 memodelkan lima bangunan wakil. {0} memakai model wakil "{1}" yang jenis dan bentuk tubuhnya serupa, jadi angka dan kontur di bawah adalah milik model wakil itu.', T(b.nama), T(n));
    const kasus = $('femKasus').value || 'K2', sig = $('femSigma').value || '1';
    const M = femJaringExcel(n); if (!M || M.E.length < 20) { $('kotakFem').hidden = true; $('kotakTanpaFem').hidden = false; st.femData = null; return; }
    const c = M.kol(kasus + 'σ' + sig), tl = v('Tebal lapis beton pelindung');
    const nilai = M.E.map((e) => num(book.get(S23, e.r, c)) / 1000); // kPa ke MPa
    const lapis = M.E.map((e) => tl > 0 && e.dm <= tl + 1e-9); // elemen lapis beton pelindung (dm ≤ t_l, sama dengan Excel blok D)
    const semua = nilai.filter(isFinite); const vmaks = Math.max(1e-6, ...semua.map(Math.abs));
    const rK = femBaris('Kala ulang banjir untuk FEM'), kalaF = rK ? String(book.A(S23, k + rK) || '') : '', rB = femBaris('Batas medan air'), batasAir = rB ? String(book.A(S23, k + rB) || '') : '';
    window.__fem = st.femData = { M, nilai, lapis, tl, kasus, sig, vmaks, kalaF, batasAir, hu: v('Tinggi muka air hulu'), Hb: Hfem, Dg: D, m, yb, xb, x3: v('Koordinat titik batu jatuh K3: x'), y3: v('Koordinat titik batu jatuh K3: y'), yf0: v('Tinggi kaki muka hulu'), Hm: v('Tinggi muka hulu (kaki') };
    // hasil: batu dan tegangan per kasus (semua angka dari sel Excel)
    const bar = (lab, dari) => femBaris(lab, dari);
    const baris = (lab, nilaiTeks, sat) => '<tr><td>' + rumus(String(teksL(S23, bar(lab), 1))) + '</td><td>' + nilaiTeks + '</td><td>' + esc(sat || satuan(lab)) + '</td></tr>';
    let hB = '<table class="fem-tabel"><tr><th colspan="3">' + T('Batu yang menumbuk') + '</th></tr>';
    hB += '<tr><td>' + T('Jenis batu') + '</td><td colspan="2">' + esc(T(jenis)) + '</td></tr>';
    hB += baris('Ukuran batu', fmt(D, 2));
    hB += baris('Massa jenis batu', fmt(rho, 0));
    hB += baris(labM, fmt(m, 0)) + (isFinite(yb) ? baris('Tinggi titik tumbukan', fmt(yb, 2)) : '') + baris('Berat batu', fmt(v('Berat batu'), 2)) + baris('Kecepatan tumbukan', fmt(v('Kecepatan tumbukan'), 2));
    hB += baris('Gaya puncak Hertz', fmt(v('Gaya puncak Hertz'), 0)) + baris('Gaya statik ekivalen', fmt(v('Gaya statik ekivalen'), 1)) + baris('Tekanan kontak maksimum', fmt(v('Tekanan kontak maksimum'), 1));
    hB += '</table>';
    const izin = { K1: [v('Tegangan tarik izin K1'), v('Tegangan tekan izin K1')], K2: [v('Tegangan tarik izin K2'), v('Tegangan tekan izin K2')] }; izin.K3 = izin.K2;
    const izinL = { K1: [v('Tarik izin lapis beton K1'), v('Tekan izin lapis beton K1')], K2: [v('Tarik izin lapis beton K2'), v('Tekan izin lapis beton K2')] }; izinL.K3 = izinL.K2;
    st.femMaks = null; let aman = 0, tot = 0; const nol = (q) => (Math.abs(q) < 5e-4 ? 0 : q); const adaL = tl > 0;
    const selV = (val, iz, tarik) => { const ok = tarik ? !(val > iz) : !(Math.abs(val) > iz); return '<td class="' + (ok ? '' : 'lebih') + '">' + fmt(nol(val), 3) + '<span class="kecil"> / ' + (tarik ? '' : '−') + fmt(iz, 2) + '</span></td>'; };
    let hT = '<table class="fem-tabel"><tr><th rowspan="2">' + T('Kasus') + '</th><th colspan="2">' + T('Tubuh pasangan batu') + '</th>' + (adaL ? '<th colspan="2">' + TF('Lapis beton {0} m', fmt(tl, 2)) + '</th>' : '') + '<th rowspan="2">' + T('Cek') + '</th></tr><tr><th>' + T('σ1 tarik / izin') + '</th><th>' + T('σ3 tekan / izin') + '</th>' + (adaL ? '<th>' + T('σ1 tarik / izin') + '</th><th>' + T('σ3 tekan / izin') + '</th>' : '') + '</tr>';
    for (const kk of ['K1', 'K2', 'K3']) {
      const r0 = bar('Kasus ' + kk); if (!r0) continue; const ambil = (lab) => { const r = bar(lab, r0); return r ? num(book.A(S23, k + r)) : NaN; };
      const s1 = ambil('Tarik terbesar σ1 di tubuh') , s3 = ambil('Tekan terbesar σ3 di tubuh'), s1L = ambil('Tarik terbesar σ1 di lapis'), s3L = ambil('Tekan terbesar σ3 di lapis'), ck = String(book.A(S23, k + bar('Cek (σ1', r0)) || '');
      const ok = /AMAN/i.test(ck) && !/TIDAK/i.test(ck); tot++; if (ok) aman++; if (kk === kasus) st.femMaks = { s1, s3, s1L, s3L, iT: izin[kk][0], iC: izin[kk][1], iTL: izinL[kk][0], iCL: izinL[kk][1], adaL };
      hT += '<tr' + (kk === kasus ? ' class="pilih"' : '') + ' title="' + esc(String(teksL(S23, r0, 1))) + '"><td>' + kk + '</td>' + selV(s1, izin[kk][0], true) + selV(s3, izin[kk][1], false) + (adaL ? selV(s1L, izinL[kk][0], true) + selV(s3L, izinL[kk][1], false) : '') + '<td><span class="lencana ' + (ok ? 'aman' : 'awas') + '">' + esc(T(ck)) + '</span></td></tr>';
    }
    hT += '</table><p class="kecil">' + T('Satuan MPa. Tarik bertanda +, tekan bertanda −. Angka kecil di belakang garis miring adalah izinnya. Elemen sampai sedalam tebal lapis dari muka hulu dan puncak dicek dengan izin beton, sisanya dengan izin pasangan batu.') + '</p>';
    const rL = bar('Cek tekan lokal'); if (rL) hT += '<p class="kecil"><b>' + rumus(String(teksL(S23, rL, 1))) + ':</b> ' + rumus(T(String(book.A(S23, k + rL) || ''))) + '</p>';
    { const iP = hT.indexOf('</table>') + 8; $('femHasil').innerHTML = hT.slice(0, iP) + '<div class="fem-dua"><div>' + hB + '</div><div>' + hT.slice(iP) + '</div></div>'; } // tabel tegangan selebar kotak, tabel batu dan catatan di bawahnya
    $('femRingkas').textContent = tot ? TF('{0} dari {1} kasus aman', aman, tot) : '';
    { const nm0 = T(jenis.replace(/\s*\([^)]*\)\s*$/, '')), nm = nm0.charAt(0).toLowerCase() + nm0.slice(1), awal = TF('{0} {1} m (± {2} kg)', nm, fmt(D, 2), fmt(m, 0)); // keterangan singkat
      const hasil = !tot ? '' : aman === tot ? TF('Hasil hitungan: {0} aman pada ketiga kasus.', awal) : TF('Hasil hitungan: {0} tidak aman pada {1} dari {2} kasus.', awal, tot - aman, tot);
      $('femKet').innerHTML = '<span class="lencana ' + (aman === tot ? 'aman' : 'awas') + '">' + esc(hasil) + '</span> ' + esc(T(sig === '1' ? 'Pilihan σ1 = tegangan paling tarik di tiap titik: merah = tertarik (paling rawan retak), biru = tertekan. Lingkaran hitam = tarik terbesar di seluruh tubuh (biasanya di tumit karena berat sendiri dan tekanan air, jadi tidak ikut batu). Lingkaran putus = tarik terbesar di sekitar titik tumbukan, ikut batu yang digeser.' : 'Pilihan σ3 = tegangan paling tekan di tiap titik: makin biru tua makin besar tekannya. Lingkaran hitam = tekan terbesar di seluruh tubuh (biasanya di kaki karena berat sendiri dan tekanan air, jadi tidak ikut batu). Lingkaran putus = tekan terbesar di sekitar titik tumbukan, ikut batu yang digeser.') + ' ' +
        T('Di satu titik bahan bisa tertarik ke satu arah sekaligus tertekan ke arah tegak lurusnya, jadi tarik terbesar dan tekan terbesar sering di tempat yang sama (titik tumbukan atau sudut tumit). Tiap tegangan dibandingkan dengan izinnya: lapis beton dengan izin beton, tubuh dengan izin pasangan batu.')) + '<b id="femDekat"></b>'; }
    const R = tabelLangkah(S23, (kL, kep) => kep[n] || 0);
    $('femLangkah').innerHTML = R.h + '<figure class="gambar18"><a href="img/fem/kontur_tegangan_K2.png" target="_blank"><img src="img/fem/kontur_tegangan_K2.png" alt="' + esc(T('Kontur tegangan σ1 (tarik) dan σ3 (tekan) kasus K2, gambar dari Excel lembar 23')) + '"></a><figcaption class="kecil">' + T('Gambar kontur dari Excel (statis, batu desain, kasus K2). Kontur di atas ikut batu yang dipilih.') + '</figcaption></figure>';
    femGambar();
  }
  function femGambar() {
    if (st.b && st.b.jenis === 'mangrove') return;
    const F = st.femData, c = $('kanvasFem'); if (!F || !c || $('kotakFem').hidden) return;
    const { M, nilai, lapis, kasus, sig } = F, P = M.P, E = M.E; const warna = femWarna(F);
    const xs = Object.values(P).map((p) => p[0]), ys = Object.values(P).map((p) => p[1]); const xmin = Math.min(...xs), xmax = Math.max(...xs), B = xmax - xmin, Hb = Math.max(...ys), yBawah = Math.min(0, ...ys);
    const Ht = Math.max(Hb, F.hu || 0), batu = kasus === 'K1' ? 0 : F.Dg;
    const u0 = -Math.max(0.05 * B, 1) - (kasus === 'K2' ? batu * 1.5 + 0.04 * B : 0), u1 = B * 1.02, y0 = yBawah - 0.06 * Ht, y1 = Ht * 1.08 + (kasus === 'K3' ? batu * 2.2 : batu * 0.6);
    const pad = { l: 12, r: 136, t: 88, b: 28 }; // atas: ruang kotak info (4 baris), kanan: skala warna
    // tinggi kanvas mengikuti perbandingan bangunan supaya gambar memenuhi lebar
    { const W0 = c.clientWidth; if (W0) { const sw = (W0 - pad.l - pad.r) / (u1 - u0), Hp = Math.round(Math.max(360, Math.min(640, pad.t + pad.b + (y1 - y0) * sw))); if (Math.abs(c.clientHeight - Hp) > 3) c.style.height = Hp + 'px'; } }
    const pr = window.devicePixelRatio || 1, W = c.clientWidth, H = c.clientHeight; if (!W) return;
    if (c.width !== Math.round(W * pr) || c.height !== Math.round(H * pr)) { c.width = Math.round(W * pr); c.height = Math.round(H * pr); }
    const x = c.getContext('2d'); x.setTransform(pr, 0, 0, pr, 0, 0); x.clearRect(0, 0, W, H);
    const s = Math.min((W - pad.l - pad.r) / (u1 - u0), (H - pad.t - pad.b) / (y1 - y0));
    const ox = pad.l + ((W - pad.l - pad.r) - (u1 - u0) * s) / 2;
    const X = (xe) => ox + ((xmax - xe) - u0) * s, Y = (y) => H - pad.b - (y - y0) * s; // x Excel diukur dari ujung hilir: dibalik agar hulu di kiri
    // muka hulu (titik Excel, dari bawah ke atas): x pada tinggi y
    const MK = M.muka.length > 1 ? M.muka : null;
    const mukaX = (y) => { if (!MK) return xmax; if (y <= MK[0][1]) return MK[0][0]; for (let k = 1; k < MK.length; k++) if (y <= MK[k][1]) { const a = MK[k - 1], c = MK[k], f = (y - a[1]) / Math.max(1e-9, c[1] - a[1]); return a[0] + (c[0] - a[0]) * f; } return MK[MK.length - 1][0]; };
    // sisi elemen: sisi yang hanya dimiliki satu elemen = tepi bangunan
    const sisi = new Map(); E.forEach((e, i) => { for (let q = 0; q < 3; q++) { const a = e.n[q], cc = e.n[(q + 1) % 3], kunci = a < cc ? a + '_' + cc : cc + '_' + a; const d = sisi.get(kunci) || { a, c: cc, el: [] }; d.el.push(i); sisi.set(kunci, d); } });
    const tepi = [...sisi.values()].filter((d) => d.el.length === 1);
    const yTepi = (xx, pilih) => { let r = null; for (const d of tepi) { const [x1, y1] = P[d.a], [x2, y2] = P[d.c]; if (x1 === x2 || (xx - x1) * (xx - x2) > 0) continue; const yy = y1 + (y2 - y1) * (xx - x1) / (x2 - x1); r = r === null ? yy : pilih(r, yy); } return r; };
    // muka tanah: di hulu setinggi puncak ujung lantai hulu, di hilir setinggi puncak ujung hilir, di bawah bangunan sampai dasar bangunan
    // (dulu garis tanah datar di y = 0, sehingga lantai hulu tampak melayang)
    const yL = Math.max(...Object.values(P).filter((p) => p[0] >= xmax - 0.05).map((p) => p[1])), yR = Math.max(...Object.values(P).filter((p) => p[0] <= xmin + 0.05).map((p) => p[1]));
    const xKiriL = 0, xKananL = W - pad.r + 10;
    // air banjir di hulu (dan di atas puncak bila h_u > H); tanah dan tubuh digambar di atasnya
    if (F.hu > 0.05 && F.hu > yL) {
      let xd; if (F.hu > Hb) { const puncak = Object.values(P).filter((p) => p[1] >= Hb - 1e-6); xd = Math.min(...puncak.map((p) => p[0])); } else xd = mukaX(F.hu);
      x.fillStyle = 'rgba(64,140,210,0.22)'; x.fillRect(xKiriL, Y(F.hu), X(xd) - xKiriL, Y(y0) - Y(F.hu));
      x.strokeStyle = '#0b4f8a'; x.lineWidth = 1.6; x.beginPath(); x.moveTo(xKiriL, Y(F.hu)); x.lineTo(X(xd), Y(F.hu)); x.stroke();
      // label air: di bawah muka air atau di dekat dasar hulu, dipilih yang lebih jauh dari batu K2 (agar tidak bertumpuk dengan label batu)
      const yA = Math.max(pad.t + 4, Y(F.hu) + 16), yD = Y(yL) - 8, yBt = kasus === 'K2' && batu > 0 ? Y(isFinite(F.yb) ? F.yb : Hb) : null;
      F.labelAir = [pad.l + 4, yBt === null || yD - yA < 20 ? yA : Math.abs(yA - yBt) >= Math.abs(yD - yBt) ? yA : yD];
    } else F.labelAir = null;
    x.fillStyle = '#e8dcc8'; x.beginPath(); x.moveTo(xKiriL, H); x.lineTo(xKiriL, Y(yL)); x.lineTo(X(xmax), Y(yL));
    { const n = 500; for (let k = 0; k <= n; k++) { const xx = xmax - B * k / n, yb = yTepi(xx, Math.min); if (yb !== null) x.lineTo(X(xx), Y(yb)); } }
    x.lineTo(X(xmin), Y(yR)); x.lineTo(xKananL, Y(yR)); x.lineTo(xKananL, H); x.closePath(); x.fill();
    x.strokeStyle = '#8d7a5b'; x.lineWidth = 1; x.beginPath(); x.moveTo(xKiriL, Y(yL)); x.lineTo(X(xmax), Y(yL)); x.moveTo(X(xmin), Y(yR)); x.lineTo(xKananL, Y(yR)); x.stroke();
    // nilai simpul = rata rata elemen di sekitarnya (berbobot luas), tiap segitiga dibagi 9 dan diwarnai menurut nilai di titik beratnya
    const jum = {}, bob = {}; E.forEach((e, i) => { if (!isFinite(nilai[i])) return; for (const k of e.n) { jum[k] = (jum[k] || 0) + nilai[i] * e.A; bob[k] = (bob[k] || 0) + e.A; } });
    const nod = (k) => (bob[k] ? jum[k] / bob[k] : 0); const bag = 3; st.femSel = [];
    st.femNod = Object.keys(bob).map((k) => ({ k, X: X(P[k][0]), Y: Y(P[k][1]), x: P[k][0], y: P[k][1], v: nod(k) })); // nilai simpul yang diwarnai kontur
    E.forEach((e, i) => {
      const [p0, p1, p2] = e.n.map((k) => P[k]), [v0, v1, v2] = e.n.map(nod);
      for (let a = 0; a < bag; a++) for (let b2 = 0; b2 < bag - a; b2++) for (const atas of [0, 1]) {
        if (atas && a + b2 >= bag - 1) continue;
        const T3 = atas ? [[a + 1, b2], [a, b2 + 1], [a + 1, b2 + 1]] : [[a, b2], [a + 1, b2], [a, b2 + 1]];
        const pt = T3.map(([l1, l2]) => { const w1 = l1 / bag, w2 = l2 / bag, w0 = 1 - w1 - w2; return [w0 * p0[0] + w1 * p1[0] + w2 * p2[0], w0 * p0[1] + w1 * p1[1] + w2 * p2[1], w0 * v0 + w1 * v1 + w2 * v2]; });
        x.fillStyle = warna((pt[0][2] + pt[1][2] + pt[2][2]) / 3); x.strokeStyle = x.fillStyle; x.lineWidth = 0.6;
        x.beginPath(); x.moveTo(X(pt[0][0]), Y(pt[0][1])); x.lineTo(X(pt[1][0]), Y(pt[1][1])); x.lineTo(X(pt[2][0]), Y(pt[2][1])); x.closePath(); x.fill(); x.stroke();
      }
      const r = Math.sqrt(e.A) * s; st.femSel.push({ X: X(e.x), Y: Y(e.y), no: i + 1, v: nilai[i], lapis: lapis[i], w: r, h: r });
    });
    // garis jaring tipis, batas lapis beton (putus) dan garis tepi tubuh (sisi yang hanya dimiliki satu elemen)
    const garisSisi = (uji, warnaG, lebar, putus) => { x.strokeStyle = warnaG; x.lineWidth = lebar; x.setLineDash(putus || []); x.beginPath(); for (const d of sisi.values()) if (uji(d)) { x.moveTo(X(P[d.a][0]), Y(P[d.a][1])); x.lineTo(X(P[d.c][0]), Y(P[d.c][1])); } x.stroke(); x.setLineDash([]); };
    garisSisi(() => true, 'rgba(29,39,51,0.12)', 0.5);
    if (F.tl > 0) garisSisi((d) => d.el.length === 2 && lapis[d.el[0]] !== lapis[d.el[1]], '#1d2733', 1.3, [5, 3]);
    garisSisi((d) => d.el.length === 1, '#1d2733', 1.4);
    F.lapisLeg = F.tl > 0; // keterangan garis putus lapis beton digambar di bawah skala warna
    if (F.labelAir) { x.font = '600 12px Segoe UI, Arial'; x.textAlign = 'left'; x.lineWidth = 3; x.strokeStyle = 'rgba(255,255,255,.92)'; const t = F.kalaF ? TF('air banjir {0}: h_u = {1} m', F.kalaF, fmt(F.hu, 2)) : TF('air banjir h_u = {0} m', fmt(F.hu, 2)); x.strokeText(t, F.labelAir[0], F.labelAir[1]); x.fillStyle = '#0b4f8a'; x.fillText(t, F.labelAir[0], F.labelAir[1]); }
    // titik terbesar pada kontur (nilai simpul yang diwarnai) = lingkaran hitam; elemen tunggal terbesar (angka tabel Excel, sebelum dirata rata) = kotak kecil bila letaknya lain
    const lebih = (a, b) => (sig === '1' ? a > b : a < b);
    let ek = null; for (const e of st.femSel) if (isFinite(e.v) && (!ek || lebih(e.v, ek.v))) ek = e;
    let nk = null; for (const q of st.femNod || []) if (isFinite(q.v) && (!nk || lebih(q.v, nk.v))) nk = q;
    const beda = ek && nk && Math.hypot(ek.X - nk.X, ek.Y - nk.Y) > 14;
    if (ek && beda) { x.strokeStyle = '#1d2733'; x.lineWidth = 1.6; x.strokeRect(ek.X - 5, ek.Y - 5, 10, 10); x.strokeStyle = '#fff'; x.lineWidth = 1; x.strokeRect(ek.X - 7, ek.Y - 7, 14, 14); }
    if (nk) { x.strokeStyle = '#1d2733'; x.lineWidth = 2; x.beginPath(); x.arc(nk.X, nk.Y, 6, 0, 2 * Math.PI); x.stroke(); x.strokeStyle = '#fff'; x.lineWidth = 1; x.beginPath(); x.arc(nk.X, nk.Y, 8, 0, 2 * Math.PI); x.stroke(); }
    // titik tumbukan: tegangan terbesar di sekitar batu (ikut batu yang digeser) = lingkaran putus; lingkaran hitam tetap tegangan terbesar di seluruh tubuh
    F.dekat = null;
    if (batu > 0) { const yi = kasus === 'K2' ? (isFinite(F.yb) ? F.yb : Hb) : (isFinite(F.y3) ? F.y3 : Hb), xi = kasus === 'K2' ? (isFinite(F.xb) ? F.xb : mukaX(yi)) : (isFinite(F.x3) ? F.x3 : mukaX(Hb)), R = Math.max(1, 1.5 * batu);
      let dk = null; for (const q of st.femNod || []) if (isFinite(q.v) && Math.hypot(q.x - xi, q.y - yi) <= R && (!dk || lebih(q.v, dk.v))) dk = q; F.dekat = dk;
      if (dk) { const sama = nk && Math.hypot(dk.X - nk.X, dk.Y - nk.Y) <= 10;
        if (!sama) { x.setLineDash([3, 2]); x.strokeStyle = '#1d2733'; x.lineWidth = 2; x.beginPath(); x.arc(dk.X, dk.Y, 7, 0, 2 * Math.PI); x.stroke(); x.setLineDash([]); x.strokeStyle = '#fff'; x.lineWidth = 1; x.beginPath(); x.arc(dk.X, dk.Y, 9.5, 0, 2 * Math.PI); x.stroke(); }
      } }
    { const el = $('femDekat'); if (el) el.textContent = F.dekat ? ' ' + TF(sig === '1' ? 'Di sekitar titik tumbukan (lingkaran putus): σ1 = {0} MPa; terbesar di seluruh tubuh (lingkaran hitam): {1} MPa.' : 'Di sekitar titik tumbukan (lingkaran putus): σ3 = {0} MPa; terbesar di seluruh tubuh (lingkaran hitam): {1} MPa.', fmt(F.dekat.v, 3), nk ? fmt(nk.v, 3) : '–') : ''; }
    // skala warna
    const cx0 = W - pad.r + 18, cy0 = pad.t + 10, ch = Math.max(110, Math.min(200, H - pad.t - pad.b - 90)), cw = 14;
    for (let k = 0; k < ch; k++) { const t = 1 - k / ch; const v = sig === '1' ? (2 * t - 1) * F.vmaks : -t * F.vmaks; x.fillStyle = warna(v); x.fillRect(cx0, cy0 + k, cw, 1.2); }
    x.strokeStyle = 'rgba(0,0,0,.35)'; x.lineWidth = 1; x.strokeRect(cx0, cy0, cw, ch);
    x.font = '11.5px Segoe UI, Arial'; x.fillStyle = '#38424c'; x.textAlign = 'left';
    const tik = sig === '1' ? [[F.vmaks, 0], [0, ch / 2], [-F.vmaks, ch]] : [[0, 0], [-F.vmaks / 2, ch / 2], [-F.vmaks, ch]];
    for (const [v, dy] of tik) { x.fillText(fmt(v, 3), cx0 + cw + 5, cy0 + dy + 4); x.beginPath(); x.moveTo(cx0 + cw, cy0 + dy); x.lineTo(cx0 + cw + 3, cy0 + dy); x.stroke(); }
    x.font = '600 12px Segoe UI, Arial'; x.fillStyle = '#1d2733'; x.fillText(sig === '1' ? T('σ1 (MPa)') : T('σ3 (MPa)'), cx0 - 6, cy0 - 8);
    x.font = '11px Segoe UI, Arial'; x.fillStyle = '#4a5663'; x.fillText(sig === '1' ? T('merah = tarik') : T('biru tua = tekan besar'), cx0 - 6, cy0 + ch + 16); if (sig === '1') x.fillText(T('biru = tekan'), cx0 - 6, cy0 + ch + 30);
    if (F.lapisLeg) { const yl = cy0 + ch + (sig === '1' ? 50 : 36); x.strokeStyle = '#1d2733'; x.lineWidth = 1.3; x.setLineDash([5, 3]); x.beginPath(); x.moveTo(cx0 - 6, yl - 4); x.lineTo(cx0 + 22, yl - 4); x.stroke(); x.setLineDash([]);
      x.fillStyle = '#4a5663'; x.fillText(T('batas lapis beton'), cx0 - 6, yl + 10); x.fillText(TF('tebal {0} m', fmt(F.tl, 2)), cx0 - 6, yl + 24); }
    // skala jarak dan arah
    const sk = niceStep(B / 4); x.fillStyle = '#1d2733'; x.fillRect(W - pad.r - sk * s, H - 12, sk * s, 4); x.textAlign = 'center'; x.font = '11px Segoe UI, Arial'; x.fillText(fmt(sk, sk < 1 ? 1 : 0) + ' m', W - pad.r - sk * s / 2, H - 16);
    x.textAlign = 'left'; x.fillStyle = '#4a5663'; x.fillText(T('← hulu'), 8, H - 10); x.textAlign = 'right'; x.fillText(T('hilir →'), W - pad.r - sk * s - 14, H - 10);
    // kotak info
    const kk = $('femKasus').selectedOptions[0]; const FD = st.femData || {}, mB = /MA ([\d.,]+) m di bawah puncak/.exec(FD.batasAir || '');
    $('femInfo').innerHTML = esc(kk ? kk.textContent : kasus) + (FD.kalaF ? '<br>' + esc(TF('Air banjir {0} (ikut tombol kala ulang di atas)', FD.kalaF)) : '') + (mB ? '<br><span class="kecil">' + esc(TF('Muka air {0} m di bawah puncak: tekanan air dianggap sampai puncak (batas atas, konservatif).', fmt(parseFloat(mB[1].replace(',', '.')), 2))) + '</span>' : '') + (nk ? '<br><b>' + TF(sig === '1' ? 'σ1 terbesar pada kontur {0} MPa' : 'σ3 terbesar pada kontur {0} MPa', fmt(Math.abs(nk.v) < 5e-4 ? 0 : nk.v, 3)) + '</b> <span class="kecil">(' + T('lingkaran hitam') + ')</span>' : '') +
      (ek && beda ? '<br><span class="kecil">' + esc(TF('Angka tabel Excel {0} MPa adalah nilai satu elemen sebelum dirata rata dengan elemen di sekitarnya (kotak kecil), sehingga warnanya di kontur tidak menonjol.', fmt(ek.v, 3))) + '</span>' : '') + femBanding(sig);
    // batu dan arah tumbukan: digambar paling akhir di atas latar yang disimpan, supaya saat diseret hanya batu yang digambar ulang
    const gambarBatu = () => {
    if (batu > 0) {
      const sd = Math.max(7, batu * s); x.fillStyle = '#6d6259'; x.strokeStyle = '#2b2520'; x.lineWidth = 1.2;
      let bx, by, ax0, ay0, ax1, ay1;
      if (kasus === 'K2') {
        const ty = isFinite(F.yb) ? F.yb : Hb;
        const tx = isFinite(F.xb) ? F.xb : mukaX(ty); // titik tumbukan di muka hulu (Excel x_b, y_b); saat diseret: titik muka hulu pada tinggi itu
        bx = X(tx) - sd - 26; by = Y(ty) - sd / 2; ax0 = bx + sd + 2; ay0 = Y(ty); ax1 = X(tx) - 3; ay1 = ay0;
        const yMin = isFinite(F.yf0) ? F.yf0 : 0, yMax = isFinite(F.yf0) && isFinite(F.Hm) ? F.yf0 + F.Hm : F.Hb;
        st.femBatu = { bx, by, sd, Y0: Y(0), s, y0, H: yMax, yMin }; // untuk menyeret batu dengan tetikus
        x.save(); x.fillStyle = '#ffd400'; x.strokeStyle = '#2b2520'; x.lineWidth = 1.2; x.beginPath(); x.arc(X(tx), Y(ty), 4, 0, 7); x.fill(); x.stroke(); x.restore();
      }
      else { st.femBatu = null; const xc = isFinite(F.x3) ? F.x3 : mukaX(Hb), yc = isFinite(F.y3) ? F.y3 : Hb; bx = X(xc) - sd / 2; by = Y(yc) - sd - 26; ax0 = X(xc); ay0 = by + sd + 2; ax1 = ax0; ay1 = Y(yc) - 3;
        x.save(); x.fillStyle = '#ffd400'; x.strokeStyle = '#2b2520'; x.lineWidth = 1.2; x.beginPath(); x.arc(X(xc), Y(yc), 4, 0, 7); x.fill(); x.stroke(); x.restore(); }
      x.beginPath(); x.rect(bx, by, sd, sd); x.fill(); x.stroke();
      x.strokeStyle = '#2b2520'; x.fillStyle = '#2b2520'; x.lineWidth = 2; x.beginPath(); x.moveTo(ax0, ay0); x.lineTo(ax1, ay1); x.stroke();
      const ang = Math.atan2(ay1 - ay0, ax1 - ax0); x.beginPath(); x.moveTo(ax1, ay1); x.lineTo(ax1 - 8 * Math.cos(ang - 0.45), ay1 - 8 * Math.sin(ang - 0.45)); x.lineTo(ax1 - 8 * Math.cos(ang + 0.45), ay1 - 8 * Math.sin(ang + 0.45)); x.closePath(); x.fill();
      x.font = '600 12px Segoe UI, Arial'; x.textAlign = kasus === 'K2' ? 'right' : 'left'; x.lineWidth = 3; x.strokeStyle = 'rgba(255,255,255,.92)';
      const lb = TF('batu {0} m, {1} kg', fmt(batu, 2), fmt(F.m, 0)); let lx = kasus === 'K2' ? bx + sd : bx + sd + 8; const ly = kasus === 'K2' ? by - 6 : by + sd / 2 + 4;
      if (x.textAlign === 'right' && lx - x.measureText(lb).width < 4) { x.textAlign = 'left'; lx = Math.max(4, bx); } // tidak terpotong tepi kiri kanvas
      x.strokeText(lb, lx, ly); x.fillStyle = '#2b2520'; x.fillText(lb, lx, ly);
      if (kasus === 'K2') { const hn = T('↕ seret batu naik turun'); x.font = '11px Segoe UI, Arial'; x.strokeText(hn, lx, by + sd + 15); x.fillStyle = '#55606b'; x.fillText(hn, lx, by + sd + 15); }
    }
    };
    { const L = st.femLatar && st.femLatar.width === c.width && st.femLatar.height === c.height ? st.femLatar : document.createElement('canvas'); L.width = c.width; L.height = c.height; const lx = L.getContext('2d'); lx.setTransform(1, 0, 0, 1, 0, 0); lx.clearRect(0, 0, L.width, L.height); lx.drawImage(c, 0, 0); st.femLatar = L; }
    st.femBatuGambar = () => { x.setTransform(1, 0, 0, 1, 0, 0); x.clearRect(0, 0, c.width, c.height); x.drawImage(st.femLatar, 0, 0); x.setTransform(pr, 0, 0, pr, 0, 0); gambarBatu(); };
    gambarBatu();
  }
  // pembanding tegangan terbesar Excel (kasus terpilih) dengan izin beton: σ1 dengan izin tarik, σ3 dengan izin tekan
  function femBanding(sig) {
    const M = st.femMaks; if (!M) return '';
    const satu = (v, iz, zona) => { if (!isFinite(v) || !(iz > 0)) return ''; const p = Math.abs(v) / iz * 100, ok = sig === '1' ? v <= iz : Math.abs(v) <= iz;
      return '<br>' + TF('{0} {1}: {2} MPa terhadap izin {3} MPa', T(zona), sig === '1' ? 'σ1' : 'σ3', fmt(Math.abs(v) < 5e-4 ? 0 : v, 3), fmt(sig === '1' ? iz : -iz, 2)) + ' <span class="lencana ' + (ok ? 'aman' : 'awas') + '">' + TF('{0}% dari izin', fmt(p, 0)) + '</span>'; };
    return sig === '1' ? satu(M.s1, M.iT, 'tubuh') + (M.adaL ? satu(M.s1L, M.iTL, 'lapis beton') : '') : satu(M.s3, M.iC, 'tubuh') + (M.adaL ? satu(M.s3L, M.iCL, 'lapis beton') : '');
  }
  function femUbah(isi) { const b = st.b; st.fem = st.fem || {}; st.fem[b.id] = Object.assign(st.fem[b.id] || {}, isi); sibuk('Menghitung…', () => { pasang(b); isiFem(); isiCek(); daftarStatus(); }); }
  function kalaAtas(b) { // kala ulang yang sedang tampil di tombol atas (bawaan sama dengan siapkan())
    if (st.kala[b.id]) return st.kala[b.id]; if (b.jenis === 'bendungan' || b.jenis === 'kolam') return 'Q25'; return b.qDesain || null;
  }
  function pasangFem(b) {
    const n = femNama(b); if (!n) return; const k = femKolom(n); if (!k) return;
    const rK = femBaris('Kala ulang banjir untuk FEM'), kq = kalaAtas(b); if (rK && /^Q(2|25|50|100|1000)$/.test(kq)) book.setA(S23, k + rK, kq); // tinggi air banjir FEM ikut kala ulang terpilih (Excel 23 baris pilihan kala)
    const u = (st.fem || {})[b.id]; if (!u) return;
    if (u.D !== undefined) book.setA(S23, k + femBaris('Ukuran batu'), u.D);
    if (u.jenis !== undefined) book.setA(S23, k + femBaris('Jenis batu'), u.jenis);
    if (u.yb !== undefined && femBaris('Tinggi titik tumbukan')) book.setA(S23, k + femBaris('Tinggi titik tumbukan'), u.yb);
    const rM = femBaris('Berat batu bila diketahui'); if (rM) book.setA(S23, k + rM, 0); // berat selalu dihitung dari jenis dan ukuran
  }
  $('femJenis').onchange = (e) => femUbah({ jenis: e.target.value });
  $('femD').oninput = (e) => { $('femDNilai').textContent = fmt(+e.target.value, 2) + ' m'; };
  $('femD').onchange = (e) => femUbah({ D: +e.target.value });
  $('femY').oninput = (e) => { $('femYNilai').textContent = TF('{0} m dari fondasi', fmt(+e.target.value, 2)); };
  $('femY').onchange = (e) => { $('femKasus').value = 'K2'; femUbah({ yb: +e.target.value }); }; // menggeser titik tumbukan langsung menampilkan kasus K2
  $('femKasus').onchange = () => isiFem(); $('femSigma').onchange = () => isiFem();
  $('femUlang').onclick = () => { if (st.fem) delete st.fem[st.b.id]; sibuk('Mengembalikan ke desain resmi…', () => { pasang(st.b); isiFem(); isiCek(); daftarStatus(); }); };
  $('kanvasFem').addEventListener('mousemove', (ev) => {
    const tip = $('femTip'), F = st.femData; if (!F || !st.femSel) return; const r = ev.target.getBoundingClientRect(), mx = ev.clientX - r.left, my = ev.clientY - r.top;
    let best = null, d = Infinity; for (const e of st.femSel) { const dd = Math.hypot((e.X - mx) / Math.max(4, e.w), (e.Y - my) / Math.max(4, e.h)); if (dd < d) { d = dd; best = e; } }
    if (!best || d > 0.9) { tip.hidden = true; return; }
    tip.hidden = false; tip.textContent = TF('elemen {0} ({1}): {2} = {3} MPa', best.no, T(best.lapis ? 'lapis beton' : 'tubuh pasangan batu'), F.sig === '1' ? 'σ1' : 'σ3', fmt(best.v, 3));
    tip.style.left = Math.min(mx + 12, r.width - tip.offsetWidth - 4) + 'px'; tip.style.top = Math.max(0, my - 30) + 'px';
  });
  $('kanvasFem').addEventListener('mouseleave', () => { $('femTip').hidden = true; });
  // seret batu naik turun langsung di gambar (kasus K2): kontur dihitung ulang saat dilepas
  { let seret = null; const kv = $('kanvasFem');
    const posisi = (ev) => { const r = kv.getBoundingClientRect(), t = ev.touches ? ev.touches[0] : ev; return { x: t.clientX - r.left, y: t.clientY - r.top }; };
    const kena = (p) => { const B = st.femBatu; return B && p.x >= B.bx - 8 && p.x <= B.bx + B.sd + 30 && p.y >= B.by - 10 && p.y <= B.by + B.sd + 10; };
    const keY = (p) => { const B = st.femBatu; return Math.max(B.yMin || 0, Math.min(B.H, (B.Y0 - p.y) / B.s + 0)); };
    const mulai = (ev) => { const p = posisi(ev); if (!kena(p)) return; seret = { y: keY(p) }; ev.preventDefault(); };
    const gerak = (ev) => { const p = posisi(ev); if (!seret) { kv.classList.toggle('seret', !!kena(p)); return; } ev.preventDefault(); const F = st.femData; seret.y = keY(p); $('femY').value = seret.y; $('femYNilai').textContent = TF('{0} m dari fondasi', fmt(seret.y, 2)); if (F) { F.yb = seret.y; F.xb = NaN; if (!seret.raf) seret.raf = requestAnimationFrame(() => { if (seret) seret.raf = 0; if (st.femBatuGambar) st.femBatuGambar(); else femGambar(); }); } };
    const lepas = () => { if (!seret) return; const y = Math.round(seret.y / (+$('femY').step || 0.05)) * (+$('femY').step || 0.05); seret = null; $('femKasus').value = 'K2'; femUbah({ yb: Math.min(+$('femY').max, y) }); };
    kv.addEventListener('mousedown', mulai); window.addEventListener('mousemove', (ev) => { if (seret || ev.target === kv) gerak(ev); }); window.addEventListener('mouseup', lepas);
    kv.addEventListener('touchstart', mulai, { passive: false }); kv.addEventListener('touchmove', gerak, { passive: false }); kv.addEventListener('touchend', lepas); }
  function isiDrainase() {
    const p = PILIH19[st.b.id]; const box = $('kotakDrain'); box.hidden = !p || !window.WB[S19]; if (box.hidden) return;
    const R = tabelLangkah(S19, (n, kep) => (n === p[0] ? kep[p[1]] || 0 : 0));
    box.querySelector('.isi19').innerHTML = R.h; $('drainRingkas').textContent = R.total ? TF('{0} dari {1} cek aman', R.aman, R.total) : '';
  }
  function isiTambahan() {
    const daftar = TAMBAHAN[st.b.id] || []; const box = $('kotakTambahan');
    box.hidden = !daftar.length; if (!daftar.length) return;
    let h = '';
    daftar.forEach(([n, kol], i) => {
      const L = LANGKAH17[n]; const judul = String(teks17(L.judul, 1)); const [jd, tj] = judul.split('▸ Tujuan:');
      h += '<details' + (i === 0 ? ' open' : '') + '><summary><b>' + rumus(jd.trim()) + '</b>' + (tj ? '<span class="kecil"> Tujuan: ' + rumus(tj.trim()) + '</span>' : '') + '</summary>';
      const cSat = kolomKepala(L, 'Satuan'), cRum = kolomKepala(L, 'Rumus'), cSum = 19;
      if (L.tabel) {
        h += '<table class="t17 om"><tr><th>Kegiatan</th><th>Aturan atau jadwal</th><th>Pelaksana</th></tr>';
        for (let r = L.baris[0]; r <= L.baris[1]; r++) {
          if (!(kol instanceof RegExp) || !kol.test(String(teks17(r, 1)))) continue;
          h += '<tr><td><b>' + rumus(teks17(r, 1)) + '</b><br>' + rumus(teks17(r, 2)) + '</td><td>' + rumus(teks17(r, 3)) + '<div class="sumber">' + rumus(teks17(r, 17)) + '</div></td><td>' + rumus(teks17(r, 13)) + '</td></tr>';
        }
        h += '</table>';
      } else {
        const kolom = L.semua || [kol];
        h += '<table class="t17">';
        if (L.semua) h += '<tr><th></th>' + kolom.map((k) => '<th>' + rumus(teks17(L.kepala, kolNo(k))) + '</th>').join('') + '</tr>';
        else h += '<tr><th></th><th>' + rumus(teks17(L.kepala, kolNo(kol))) + '</th><th></th></tr>';
        for (let r = L.baris[0]; r <= L.baris[1]; r++) {
          const A = teks17(r, 1); if (A === '') continue;
          const B = teks17(r, 2); const ada = kolom.some((k) => teks17(r, kolNo(k)) !== '');
          if (!B && !ada) { h += '<tr class="subjudul"><td colspan="' + (kolom.length + 2) + '">' + rumus(A) + '</td></tr>'; continue; }
          const rum = cRum ? teks17(r, cRum) : ''; const sum = teks17(r, cSum);
          h += '<tr><td>' + rumus(A) + (B ? ' <i>' + rumus(B) + '</i>' : '') + (rum ? '<div class="rumus">' + rumus(rum) + '</div>' : '') + (sum ? '<div class="sumber">' + rumus(sum) + '</div>' : '') + '</td>' +
            kolom.map((k) => '<td class="nilai">' + nilai17(r, k) + '</td>').join('') + (L.semua ? '' : '<td class="satuan">' + rumus(cSat ? teks17(r, cSat) : '') + '</td>') + '</tr>';
        }
        h += '</table>';
      }
      for (const r of L.bacaan) h += '<p class="bacaan">' + rumus(teks17(r, 1)) + '</p>';
      h += '</details>';
    });
    const ubah = Object.keys(st.u17).length;
    $('tambahanRingkas').textContent = ubah ? TF('{0} masukan diubah, tekan Reset untuk kembali', ubah) : '';
    box.querySelector('.isi17').innerHTML = h;
    box.querySelectorAll('input.masuk17').forEach((el) => {
      el.onchange = () => { const v = parseFloat(el.value.replace(',', '.')); if (!isFinite(v)) return; st.u17[el.dataset.a] = v; const buka = [...box.querySelectorAll('details')].map((d) => d.open); sibuk('Menghitung ulang…', () => { segar(); box.querySelectorAll('details').forEach((d, i) => { d.open = buka[i]; }); }); };
    });
  }

  // ---------- CFD (port model Excel 20, 21, 22) ----------
  const KUNCI_A = { 30: 'tipe', 31: 'Hb', 32: 'hn', 33: 'bl', 34: 'Bq', 35: 'C', 36: 'mu', 37: 'bt', 38: 'md', 39: 'Ds', 40: 'Ls', 41: 'an', 42: 'yup', 43: 'Cc', 44: 'hg', 45: 'Q2', 46: 'Q25', 47: 'Q50', 48: 'Q100', 49: 'Br', 50: 'ng', 51: 'tp', 52: 'Lp', 53: 'S', 54: 'Bd', 55: 'ang' };
  const kc = $('kanvasCfd'), cctx = kc.getContext('2d');
  const cf = { m: null, jalan: false };
  function pelimpahKeTabelA(b, A, kk) { // masukan model CFD mercu (Excel 20 tabel A) dari bentuk pelimpah dan debit pelimpah puncak kala ini (DATA_PENELUSURAN kolom debit pelimpah)
    const G = b.seriKol ? geoPelimpah(b) : geoPelimpahBeton(b); let Os = 0; seriRevisi('', ''); for (const r of indeksSR[b.seriR + '|' + (kk === 'PMF' ? 'QPMF' : kk)] || []) Os = Math.max(Os, num(book.get(SR, r, 6)) || 0);
    if (!(Os > 0)) Os = Math.max(0.1, ...(st.ser.Os || [0.1])); const cel = G.cel, hP = cel ? G.za + Math.pow(Os / (G.Cw * G.B), 2 / 3) : NaN, lewatUtama = cel && hP > G.hs;
    Object.assign(A, { tipe: 1, Hb: G.za, hn: G.za, bl: 0, Bq: cel && !lewatUtama ? cel.bc : G.B, C: G.Cw, mu: G.beton ? Math.max(0.05, n05(b, 'Kemiringan muka hulu') || 0.05) : 0.05, bt: Math.max(1, G.xt || 1), md: G.beton ? G.md : 2, Ds: G.Ds, Ls: G.Lk, an: Math.max(0.5, Math.min(2, G.Ds || 1)), yup: 0, Cc: 1, hg: 0, ng: 1, tp: 0 });
    A.Lp = A.bt + (A.mu + A.md) * A.Hb; A.Br = A.Bq + 6; A[kk] = Os; A['Q' + kk.slice(1)] = Os; // PMF: kunci model CFD 'Q' + KT
    return A;
  }
  function tabelA(ci) { const A = {}; for (const r in KUNCI_A) A[KUNCI_A[r]] = num(book.get('20_CFD_KONTROL', r - 1, 2 + ci)); return A; }
  // floodway baru: CFD di bangunan masuk (pelimpah samping, Excel 20 kolom 'Floodway inlet' tipe 1), memakai model CFD Excel biasa
  const PROFIL = { bendung: 1, sabo: 1, checkdam: 1, bendungan: 1 };
  // kolam: pilihan bagian inlet / kolam / outlet dari 18 langkah J (baris 'Pilihan CFD' berisi nama kolom tabel A 20_CFD_KONTROL)
  function cfdKolam(b) { return kolomBagian(b, $('cfdBagian').value); }
  // kolom tabel A 20_CFD_KONTROL untuk bagian kolam (inlet / kolam / outlet), dari 18 langkah J baris 'Pilihan CFD'
  function kolomBagian(b, bag) {
    const c = KOL18[b.id]; if (!c || !window.WB[S18]) return null;
    const cari = (pfx, tepat) => { const g = window.WB[S18]; for (let r = 1; r <= g.length; r++) { const a = g[r - 1] ? String(g[r - 1][0] || '').trim() : ''; if (tepat ? a === pfx : a.startsWith(pfx)) return r; } return -1; };
    const rP = cari('Pilihan CFD'); if (rP < 0) return null;
    const nama = String(selL(S18, rP, c)).split(';').map((x) => x.trim());
    const nm = bag === 'ou' ? nama[1] : nama[0];
    const hdr = window.WB['20_CFD_KONTROL'][28] || []; let ci = -1; for (let k = 2; k < hdr.length; k++) if (String(hdr[k]).trim() === nm) ci = k - 2;
    const rK = cari(bag === 'in' ? 'Inlet' : bag === 'ko' ? 'Kolam' : 'Outlet', true);
    const ket = (rK > 0 ? String(teksL(S18, rK, c)) + '. ' : '') + TF('Model CFD: kolom "{0}" lembar 20_CFD_KONTROL.', nm);
    if (b.seriRK && st.ser && st.ser.revisi && bag !== 'ko') { // outlet / celah mengikuti Excel revisi 06 langkah 6G
      const c6 = nilai6G(/^Mercu pelimpah samping masuk = mercu tetap keluar/), L6 = nilai6G(/^Panjang pelimpah samping dan mercu keluar/);
      const tR = b.seriRK === 'K2' && bag === 'ou' && isFinite(c6) ? TF('mercu tetap c {0} m, L {1} m, tanpa pipa (Excel desain akhir lembar 06 langkah 6G)', fmt(c6, 2), fmt(L6, 0)) : b.seriRK === 'K1' && bag === 'ou' ? T('mercu tetap 100 m tanpa celah dasar (Excel desain akhir lembar 06 langkah 6G)') : '';
      if (tR) return { ci, atas: false, ket: tR + '. ' + TF('Model CFD: kolom "{0}" lembar 20_CFD_KONTROL, masukan mercu tetap dari Excel desain akhir.', nm), nm: nm.replace(/ outlet pipa$/, ' outlet mercu tetap'), teks: tR };
    }
    return { ci, atas: bag === 'ko', ket, nm, teks: rK > 0 ? String(teksL(S18, rK, c)) : '' };
  }
  function cfdSiapkan() {
    const b = st.b; const kb = cfdKolam(b); const plD = b.jenis === 'bendungan' && bagDam(b) === 'pl' && b.tipe !== 'bendunganKering'; const ciB = kb ? kb.ci : b.cfd !== undefined ? b.cfd : plD ? 14 : undefined; const ada = ciB !== undefined && ciB >= 0; // bendungan urugan: kolom bendungan beton dipakai sebagai cetakan, semua masukan diganti pelimpah
    $('kotakCfd').hidden = !ada; $('kotakTanpaCfd').hidden = ada; $('cfdBagianL').hidden = !kb; $('cfdBagianKet').hidden = !kb;
    if (!ada) { cf.m = null; return; }
    if (kb && kb.atas) { $('cfdTampak').value = '2'; $('cfdTampak').disabled = true; cf.paksaAtas = true; } else { if (cf.paksaAtas) $('cfdTampak').value = '1'; cf.paksaAtas = false; $('cfdTampak').disabled = false; }
    if (kb) $('cfdBagianKet').textContent = kb.ket;
    // pilihan banjir CFD: bendungan hanya punya seri penelusuran Q25 dan Q1000 di Excel
    // banjir CFD = kala ulang yang dipilih di atas (satu tombol untuk animasi dan CFD)
    const kk = /^Q\d+$/.test(st.ser.kunci || '') || (plD && st.ser.kunci === 'PMF') ? st.ser.kunci : 'Q25';
    const A = tabelA(ciB); const KT = kk.slice(1); if (plD) pelimpahKeTabelA(b, A, kk); if (!isFinite(A[kk])) A[kk] = debitKala(b, kk);
    if (!isFinite(A[kk]) && kb && st.ser && st.ser.I) { const dr = $('cfdBagian').value === 'ou' ? st.ser.O : st.ser.I; A[kk] = Math.max(0.1, ...(st.ser.halus && st.ser.halus[$('cfdBagian').value === 'ou' ? 'O' : 'I'] || dr)); } // kolam Q1000: debit terbesar deret penelusuran kala ini (tabel A hanya Q2 sampai Q100)
    $('cfdKalaKet').textContent = TF('Banjir {0}, ikut pilihan kala ulang di atas', kk);
    const par = { DIN: $('cfdDin').checked ? 1 : 0 };
    // floodway (potongan memanjang dan potongan melintang pipa)
    cf.fw = b.jenis === 'floodway'; cf.pipa = null; cf.namaGrafik = null; labelTampakCfd(cf.fw);
    $('cfdPutar').disabled = false; $('cfdDin').disabled = false;
    if (cf.fw) {
      cf.atas = false; cf.riwayat = []; cf.partikel = []; cf.m = null; window.__cf = cf;
      if ($('cfdTampak').value === '2') {
        cf.profil = false; cf.pipa = pipaMelintangFw(); cf.vSkala = cf.pipa.vSkala; if (cf.jalan) $('cfdPutar').click(); $('cfdPutar').disabled = true; $('cfdDin').disabled = true;
        $('cfdKalaKet').textContent = TF('Banjir {0}, ikut pilihan kala ulang di atas', kk);
        $('cfdKet').textContent = T('Potongan melintang pipa RCP: kecepatan aliran searah pipa (tegak lurus layar, menuju hilir) saat pipa mengalir penuh dan alirannya sudah berkembang. Dihitung dari persamaan momentum aliran turbulen penuh dengan viskositas pusar (eddy viscosity) parabolik, yang untuk pipa bulat memberi sebaran logaritmik hukum dinding (Prandtl dan von Kármán), dengan kekasaran disesuaikan agar faktor gesek sama dengan f Excel dan debitnya sama dengan debit floodway Excel pada puncak banjir. Air paling cepat di tengah dan nol di dinding. Bentuk sebarannya sama di sepanjang pipa yang lurus; yang berubah hanya tekanannya. Diameter, faktor gesek Darcy dan tebal timbunan dari Excel 09.');
        gambarCfd(); return;
      }
      cf.profil = true; const buatF = () => buatFwPanjang(par); cf.vSkala = skalaKecepatan(buatF); cf.m = buatF(); window.__cf = cf;
      cf.namaGrafik = ['muka air kolam masuk (m)', 'garis tekanan di ujung potongan (m)'];
      for (let n = 0; n < 30; n++) { cf.m.langkahWaktu(); catatCfd(); }
      $('cfdKalaKet').textContent = TF('Banjir {0}, ikut pilihan kala ulang di atas', kk);
      $('cfdKet').textContent = (st.ser.hglR ? TF('Potongan memanjang floodway di inlet: air sungai masuk lewat pelimpah samping ke kolam inlet, melewati kisi, lalu masuk mulut pipa RCP dan mengalir penuh bertekanan. Ditampilkan {0} m kolam inlet dan 40 m pertama pipa. Garis putus biru tua = garis tekanan (H₀ = muka air kolam inlet, lalu turun sebesar kehilangan masuk dan tinggi kecepatan di mulut pipa, kemudian kehilangan gesek). Potongan 2D selebar pipa, jadi kecepatan di kolam inlet tampak lebih besar daripada kolam sebenarnya yang lebih lebar. Data dari Excel desain akhir lembar 01, 02 dan DATA_FLOODWAY. ', fmt(st.ser.Lk, 0)) : T('Potongan memanjang floodway di inlet: air sungai masuk lewat pelimpah samping ke kolam masuk, melewati kisi, lalu masuk mulut pipa RCP dan mengalir penuh bertekanan. Ditampilkan 12 m kolam masuk dan 40 m pertama pipa. Garis putus biru tua = garis tekanan (H₀ = muka sungai − kehilangan kisi, lalu turun sebesar kehilangan masuk dan tinggi kecepatan di mulut pipa, kemudian kehilangan gesek). Potongan 2D selebar pipa, jadi kecepatan di kolam masuk tampak lebih besar daripada kolam sebenarnya yang lebih lebar. Data dari Excel 09 langkah A sampai C dan Tabel E1. ')) +
        T('Hasil CFD bersifat ilustrasi pola arus, bukan pengganti uji model fisik.');
      gambarCfd(); return;
    }
    cf.atas = $('cfdTampak').value === '2'; cf.profil = !cf.atas && PROFIL[b.jenis] && !plD; // bendungan satu animasi: CFD di potongan pelimpah (model mercu Excel 20)
    cf.riwayat = []; cf.partikel = [];
    const parA = cf.atas ? Object.assign({}, par, { kedalaman: kedalamanAtas(b, A, KT, par) }) : null;
    const buat = () => cf.profil ? buatProfil(b, A, KT, par) : cf.atas ? new CFD.Atas(A, KT, parA) : new CFD.Samping(A, KT, par);
    // tampak atas: batas merah tidak lebih kecil dari tampak samping bangunan yang sama, supaya warna kedua tampak bisa dibandingkan
    cf.vSkala = skalaKecepatan(buat); if (cf.atas && !cf.paksaAtas) { const vs = skalaKecepatan(() => buatSisi(b, A, KT, par)); if (vs && !(cf.vSkala >= vs)) cf.vSkala = vs; }
    cf.m = buat(); window.__cf = cf;
    // beberapa langkah awal agar aliran awal terbentuk (sama dengan RESET lalu F9 di Excel)
    for (let n = 0; n < (cf.profil ? 30 : 60); n++) { cf.m.langkahWaktu(); catatCfd(); }
    $('cfdKet').textContent = T(plD ? (b.seriKol ? 'Bendungan: potongan pelimpah di tumpuan, sama dengan animasi di atas. Banjir puncak kala ini lewat ambang pelimpah, turun di saluran peluncur ke kolam olak; tubuh bendungan tidak dilimpasi. Bentuk dari lembar 25 blok F, debit pelimpah dari Excel desain akhir lembar 03. ' : 'Bendungan: potongan lewat mercu pelimpah, sama dengan animasi di atas. Banjir puncak kala ini mengalir di atas mercu WES, turun di muka hilir ke kolam olak. Bentuk dari lembar 05, debit pelimpah dari Excel desain akhir lembar 03. ') : b.jenis === 'bendungan' ? 'Bendungan: air waduk (muka air puncak banjir yang dipilih) keluar lewat lubang dasar; debit lubang mengikuti penelusuran banjir Excel. ' : '') +
      T(b.jenis === 'floodway' ? 'Floodway: potongan kolam masuk di inlet (Excel lembar 20 kolom Floodway inlet). Dinding setinggi mercu di atas lantai kolam masuk, lubang di bawahnya adalah mulut pipa RCP D 2,5 m yang terendam. Yang dibaca adalah pola arus di kolam masuk dan di mulut pipa; bagian sesudah lubang hanya ilustrasi, karena di lapangan air langsung masuk pipa tertutup. ' : '') +
      (cf.atas ? T('Tampak atas: kedalaman air tiap penampang diambil dari tampak samping, jadi kecepatan naik di atas mercu dan di hilir bangunan. ') : '') + T(cf.atas && !cf.paksaAtas ? 'Skala warna kecepatan tetap selama simulasi dan batas merahnya tidak lebih kecil dari tampak samping. ' : 'Skala warna kecepatan tetap selama simulasi. ') +
      T('Hasil CFD bersifat ilustrasi pola arus, pusaran dan zona endap, bukan pengganti HEC-RAS atau uji model fisik. Endapan dipercepat dengan faktor morfologi 200 (Roelvink 2006) dan dibatasi setengah kedalaman air, jadi yang dibaca adalah polanya, bukan tebal sebenarnya.');
    gambarCfd();
  }
  // model tampak samping tanpa mengubah keadaan CFD yang sedang tampil (dipakai tampak atas untuk kedalaman dan skala warna)
  function buatSisi(b, A, KT, par) {
    if (!PROFIL[b.jenis] || (b.jenis === 'bendungan' && bagDam(b) === 'pl' && b.tipe !== 'bendunganKering') || (b.jenis === 'bendungan' && !st.lubang)) return new CFD.Samping(A, KT, par); // potongan pelimpah: model mercu tabel A, sama dengan tampak samping
    const simpan = { dom: cf.dom, bukaan: cf.bukaan, ket: cf.ket }, m = buatProfil(b, A, KT, par); Object.assign(cf, simpan); return m;
  }
  // tampak atas: kedalaman air tiap penampang diambil dari model tampak samping yang sama, supaya kecepatan rata rata kedalaman
  // naik di atas mercu dan di hilir bangunan seperti di tampak samping (dulu kedalaman tetap = kedalaman hulu, jadi tidak ada percepatan)
  function kedalamanAtas(b, A, KT, par) {
    const sm = buatSisi(b, A, KT, par);
    const n = sm.NX || CFD.NX, sx = [], sh = [], pr = sm instanceof CFD.Profil;
    for (let i = 1; i <= n; i++) { const zb = sm.zb[i], zs = pr ? Math.max(zb + 0.02, sm.o.muka(sm.x[i], 1, 0)) : sm.zs[i], zh = pr ? sm.zh[i] : null; sx.push(sm.x[i]); sh.push(Math.max(0.15, (zh !== null && zh !== undefined ? Math.min(zs, zh) : zs) - zb)); }
    // ruas tubuh bangunan di tampak samping: dari kaki hulu (dasar mulai naik) melewati puncak sampai kaki hilir (dasar terendah sesudah puncak); bendungan: ruas lubang
    const zb = (k) => sm.zb[k + 1], z0 = zb(0); let iu = -1, id = -1;
    for (let k = 0; k < n; k++) if (pr && sm.zh[k + 1] !== null && sm.zh[k + 1] !== undefined) { if (iu < 0) iu = k; id = k; }
    if (iu < 0) { let ic = 0; for (let k = 1; k < n; k++) if (zb(k) > zb(ic) + 1e-9) ic = k; if (zb(ic) <= z0 + 0.05) return null;
      iu = ic; while (iu > 0 && zb(iu - 1) > z0 + 0.05) iu--;
      let zmin = Infinity; for (let k = ic; k < n; k++) zmin = Math.min(zmin, zb(k)); id = ic; while (id < n - 1 && zb(id) > zmin + 0.05) id++; }
    const xa = sx[iu], xb = sx[Math.max(id, iu + 1)];
    const hAt = (x) => { if (x <= sx[0]) return sh[0]; if (x >= sx[n - 1]) return sh[n - 1]; let k = 1; while (sx[k] < x) k++; const f = (x - sx[k - 1]) / (sx[k] - sx[k - 1]); return sh[k - 1] + (sh[k] - sh[k - 1]) * f; };
    return (x, At) => hAt(x < At.xs ? xa - (At.xs - x) : x <= At.xs + At.Lp ? xa + (x - At.xs) / Math.max(1e-6, At.Lp) * (xb - xa) : xb + (x - At.xs - At.Lp)); // ruas bangunan tampak atas dipetakan ke ruas bangunan tampak samping
  }
  // skala warna kecepatan tetap selama satu jalan CFD, supaya angka batas merah tidak naik terus. Model yang sama dijalankan
  // dulu di belakang layar sampai debit penuh (T > 22 s bila gelombang DIN), persentil 99,5 kecepatan sel basah terbesar
  // selama itu dipakai sebagai batas merah (dibulatkan ke atas 0,5 m/s)
  function p995(m) {
    const U = m.u, V = m.w || m.v, G = m.gk, vals = [];
    for (let k = 0; k < G.length; k++) if (G[k] === 0 || G[k] === 3 || G[k] === 4) vals.push(Math.hypot(U[k], V[k]));
    if (!vals.length) return NaN; vals.sort((a, b) => a - b); return vals[Math.floor(0.95 * (vals.length - 1))]; // persentil 95: 5 % sel tercepat tampil merah tua, warna menengah ikut terpakai
  }
  function skalaKecepatan(buat) {
    const m = buat(), din = m.par && m.par.DIN, t0 = performance.now(); let best = 0, n = 0, cad = NaN;
    while (n < 4000 && performance.now() - t0 < 2500) {
      m.langkahWaktu(); n++;
      if (n % 10) continue; const p = p995(m); if (!isFinite(p)) continue;
      if (!din || m.T >= 22) best = Math.max(best, p); else cad = Math.max(isFinite(cad) ? cad : 0, p / Math.max(0.15, m.f || 1) * 1.09);
      if (din ? m.T > 40 : n >= 600) break;
    }
    const v = best > 0 ? best * 1.05 : cad; return isFinite(v) && v > 0 ? Math.ceil(v * 2) / 2 : null;
  }
  // model profil: bentuk padat dan muka air sama dengan gambar animasi di atas
  function buatProfil(b, A, KT, par) {
    const L = st.geo.L; const j = b.jenis;
    let Qk, muka, q, cache = { f: null, W: null, I: null }; cf.bukaan = null;
    if (j === 'bendungan') {
      const kunci = KT === '1000' ? 'Q1000' : 'Q25'; const s2 = seriWaktu(b, kunci); const ip = s2.H.indexOf(Math.max(...s2.H));
      const h = s2.H[ip], Ot = s2.O[ip], O = s2.Ol ? s2.Ol[ip] : Ot; Qk = O; q = O / Math.max(s2.Ol ? 0.05 : 0.5, st.lubang.z1 - st.lubang.z0) / (s2.Ol ? 1 : Math.max(1, A.Bq || 3)); // revisi: lewat lubang hanya air baku, banjir lewat pelimpah
      cf.ket = { h, O, kunci };
      const lb = st.lubang; muka = (x, f) => { if (cache.f !== f) { cache.f = f; cache.W = airBendungan(h, Ot * f); } const t = zAt(cache.W, x, 'r');
        if (lb && h > lb.z0 && x >= lb.xAkhir) { if (!cache.J || cache.Jf !== f) { cache.J = lintasanJet(lb, O * f, cache.W); cache.Jf = f; } const P = cache.J.pts;
          if (x < cache.J.xs) return Math.max(t, Math.min(lb.z1, P[0][2]));
          if (x <= P[P.length - 1][0]) { for (let q = 1; q < P.length; q++) if (x <= P[q][0]) { const a = (x - P[q - 1][0]) / Math.max(1e-6, P[q][0] - P[q - 1][0]); return Math.max(t, P[q - 1][2] + (P[q][2] - P[q - 1][2]) * a); } } }
        if (lb && x >= lb.x0 && x <= lb.x1 && h > lb.z0) return Math.max(t, Math.min(lb.z1, zAt(L.s, x), h));
        return t; };
    } else if (b.tipe === 'bendungGerak') {
      // bendung gerak: air lewat di bawah daun pintu (bukaan dari ambang 0 sampai dasar pintu), lalu ke kolam olak hilir
      Qk = num(debitKala(b, 'Q' + KT)); q = Qk / Math.max(1, A.Bq); airBG(b, Qk); const P0 = st.bukaPintu;
      muka = (x, f) => { if (cache.f !== f) { cache.f = f; cache.W = airBG(b, Qk * f).W; cache.P = Object.assign({}, st.bukaPintu); } const P = cache.P;
        const hu = cache.W[0][1], tl = cache.W[cache.W.length - 1][1];
        if (x < P.x0) return hu; if (x <= P.x1) return Math.min(P.buka, hu);
        const d = x - P.x1, zg = Math.min(P.buka, hu); return Math.max(tl, zg - 9.81 / (2 * 16) * d * d, bawahAir(x) + 0.1); };
      cf.bukaan = { x0: P0.x0, x1: P0.x1, z0: 0, z1: () => Math.min(st.bukaPintu.buka, st.bukaPintu.hg + 10), gate: true };
    } else {
      Qk = num(debitKala(b, 'Q' + KT)); q = Qk / Math.max(1, A.Bq);
      muka = (x, f) => {
        if (cache.f !== f) {
          cache.f = f; cache.W = airBendung(Qk * f).W; cache.I = infoTempel(cache.W);
          // muka air disampel lalu dihaluskan dengan lintasan pancaran jatuh (sama seperti animasi)
          let xa = Infinity, xb = -Infinity; for (const k in L) for (const [xx] of L[k]) { xa = Math.min(xa, xx); xb = Math.max(xb, xx); }
          const n = 600, dx = (xb - xa) / n, arr = [];
          for (let k = 0; k <= n; k++) { const xx = xa + dx * k; const tp = zAt(cache.W, xx, 'r'); arr.push(tp <= -90 ? -99 : tempel(cache.I, xx, tp, bawahAir(xx))); }
          if (b.tipe !== 'bendungGerak') { let laju = 0, perc = 0; for (let k = 1; k <= n; k++) { const pv = arr[k - 1], tg = arr[k]; if (pv <= -90 || tg <= -90) { laju = 0; continue; }
            if (tg < pv - laju - 1e-3) { if (laju === 0) { const dd = Math.max(0.3, pv - bawahAir(xa + dx * (k - 1))); perc = dx * dx / (1.3 * dd); } laju += perc; arr[k] = Math.max(tg, pv - laju); } else laju = Math.max(0, Math.min(laju, pv - tg)); } }
          cache.A = { xa, dx, arr };
        }
        const A0 = cache.A; const u = (x - A0.xa) / A0.dx; const i0 = Math.max(0, Math.min(A0.arr.length - 2, Math.floor(u))); const a0 = A0.arr[i0], a1 = A0.arr[i0 + 1];
        if (a0 <= -90 || a1 <= -90) return a0 <= -90 ? a1 : a0; return a0 + (a1 - a0) * Math.max(0, Math.min(1, u - i0));
      };
    }
    let x0 = Infinity, x1 = -Infinity, z0 = Infinity, z1 = -Infinity;
    for (const k in L) for (const [x, z] of L[k]) { x0 = Math.min(x0, x); x1 = Math.max(x1, x); if (z > -90) z0 = Math.min(z0, z); }
    for (let k = 0; k <= 200; k++) { const x = x0 + (x1 - x0) * k / 200; z1 = Math.max(z1, muka(x, 1.12)); }
    z0 = Math.max(z0, Math.min(...[...Array(201)].map((_, k) => bawahAir(x0 + (x1 - x0) * k / 200))) - 0.6);
    if (j === 'bendungan') z1 = Math.max(z1, st.lubang.z1 + 1);
    z1 += 0.06 * (z1 - z0); cache.f = null;
    const lub = st.lubang;
    const dasar = (x) => (b.tipe === 'bendungGerak' && x >= st.bukaPintu.x0 && x <= st.bukaPintu.x1 ? 0 : lub && x >= lub.x0 && x <= lub.x1 ? lub.z0 : bawahAir(x));
    const atapLubang = b.tipe === 'bendungGerak' ? (x) => (x >= st.bukaPintu.x0 && x <= st.bukaPintu.x1 ? st.bukaPintu.buka : null)
      : (x) => (lub && x >= lub.x0 && x <= lub.x1 && zAt(st.geo.L.s, x) >= lub.z1 ? lub.z1 : null);
    const rasio = (x1 - x0) / (z1 - z0); const nz = Math.round(Math.max(40, Math.min(72, 160 / Math.max(1.6, rasio) * 1.3))); const nx = Math.round(Math.min(190, Math.max(110, nz * rasio * 0.9)));
    cf.dom = { x0, x1, z0, z1, Qk };
    return new CFD.Profil({ x0, x1, z0, z1, nx, nz, dasar, atapLubang, muka, q }, par);
  }
  // nama pilihan Tampak: floodway memakai potongan memanjang dan melintang pipa
  function labelTampakCfd(fw) {
    const o = $('cfdTampak').options; o[0].textContent = T(fw ? 'potongan memanjang (inlet dan pipa)' : 'samping (potongan memanjang)'); o[1].textContent = T(fw ? 'potongan melintang pipa' : 'atas (denah)');
  }
  // debit floodway terbesar pada kala ulang terpilih dan muka sungai saat itu (Excel 09 Tabel E1)
  function fwPuncak() { const S = st.ser; const Qp = Math.max(0, ...S.Q); const zk = S.zkol && S.zkol[S.tPk]; return { Qp, zr: isFinite(zk) ? zk : S.zr[S.tPk], Qs: S.Qs[S.tPk] }; } // floodway baru: muka kolam inlet
  // potongan memanjang: kolam masuk (12 m) → kisi → dinding kepala dan mulut pipa → 40 m pipa penuh bertekanan
  function buatFwPanjang(par) {
    const S = st.ser, F = fwPuncak(), D = S.D, A = Math.PI * D * D / 4, g = 9.81, Kin = 0.5; // koefisien masuk 0,5 (Excel 09 baris ΣK: masuk 0,5)
    const Lk = S.Lk > 0 ? S.Lk : 12, Lp = 40, xs0 = -0.5, I = isFinite(S.I) && S.I > 0 ? S.I : 0.001, Qp = Math.max(F.Qp, 0.05);
    const inv = (x) => S.zi - I * Math.max(0, x);
    const H0 = (Q) => F.zr - S.hk * Math.pow(Q / S.Qd, 2);
    const hgl = (x, Q) => { const V = Q / A, hv = V * V / (2 * g); return x < xs0 ? H0(Q) : H0(Q) - (1 + Kin) * hv - S.fD * Math.max(0, x) / D * hv; };
    const dasar = (x) => (x < xs0 ? S.zk : x < 0 ? S.zi : inv(x));
    const atapLubang = (x) => (x >= xs0 ? inv(x) + D : null);
    const muka = (x, f) => hgl(x, Qp * f);
    const x0 = -Lk, x1 = Lp, z0 = S.zk - 0.7, z1 = Math.max(H0(Qp), S.zg0, S.zi + D + 1) + 0.9;
    const rasio = (x1 - x0) / (z1 - z0); const nz = Math.round(Math.max(44, Math.min(72, 160 / Math.max(1.6, rasio) * 1.3))); const nx = Math.round(Math.min(190, Math.max(110, nz * rasio * 0.9)));
    cf.dom = { x0, x1, z0, z1, Qk: Qp }; cf.fwP = { H0, hgl, xs0, inv, D, A, Kin, zr: F.zr, Qp, Lk, Lp, kosong: F.Qp < 0.05 };
    return new CFD.Profil({ x0, x1, z0, z1, nx, nz, dasar, atapLubang, muka, q: 4 * Qp / (Math.PI * D) }, par);
  }
  // kolam masuk, dinding kepala, kisi dan garis tekanan di potongan memanjang floodway
  const L0t = (x) => (st.geo.L.t ? zAt(st.geo.L.t, x) : st.ser.zg0);
  function gambarKolamFw(m, V) {
    const S = st.ser, P = cf.fwP, X = V.X, Z = V.Z, d = cf.dom; const zTop = Math.max(P.H0(P.Qp), S.zg0) + 0.5;
    const isiPola = (gaya) => pola[gaya] || WARNA[gaya];
    cctx.save();
    { const tw = isFinite(S.tw) ? S.tw : 0.23, xs = [...Array(41)].map((_, k) => d.x1 * k / 40), L = st.geo.L;
      const bidang = (atasF, bawahF, gaya) => { cctx.beginPath(); xs.forEach((x, k) => (k ? cctx.lineTo(X(x), Z(atasF(x))) : cctx.moveTo(X(x), Z(atasF(x))))); for (let k = xs.length - 1; k >= 0; k--) cctx.lineTo(X(xs[k]), Z(bawahF(xs[k]))); cctx.closePath(); cctx.fillStyle = isiPola(gaya); cctx.fill(); };
      const zt = (x) => (L.t ? zAt(L.t, x) : S.zg0);
      bidang(zt, (x) => P.inv(x) + P.D + tw, 'urug'); bidang((x) => P.inv(x) + P.D + tw, (x) => P.inv(x) + P.D, 'beton'); bidang((x) => P.inv(x), (x) => P.inv(x) - tw, 'beton'); bidang((x) => P.inv(x) - tw, () => d.z0, 'tanah');
      cctx.strokeStyle = '#6d4c41'; cctx.lineWidth = 1.4; cctx.beginPath(); xs.forEach((x, k) => (k ? cctx.lineTo(X(x), Z(zt(x))) : cctx.moveTo(X(x), Z(zt(x))))); cctx.stroke();
      cctx.strokeStyle = '#4a4f55'; cctx.lineWidth = 1; for (const zf of [(x) => P.inv(x) + P.D, (x) => P.inv(x)]) { cctx.beginPath(); xs.forEach((x, k) => (k ? cctx.lineTo(X(x), Z(zf(x))) : cctx.moveTo(X(x), Z(zf(x))))); cctx.stroke(); } }
    cctx.fillStyle = isiPola('tanah'); cctx.fillRect(X(d.x0), Z(S.zk - 0.4), X(P.xs0) - X(d.x0), Z(d.z0) - Z(S.zk - 0.4));
    cctx.fillStyle = isiPola('beton'); cctx.fillRect(X(d.x0), Z(S.zk), X(0) - X(d.x0), Z(S.zk - 0.4) - Z(S.zk)); // lantai kolam masuk
    cctx.fillRect(X(P.xs0), Z(S.zi), X(0) - X(P.xs0), Z(S.zk - 0.4) - Z(S.zi)); // ambang bak pasir di bawah mulut pipa
    cctx.fillRect(X(P.xs0), Z(zTop), X(0) - X(P.xs0), Z(S.zi + P.D) - Z(zTop)); // dinding kepala di atas mulut pipa
    cctx.strokeStyle = '#4a4f55'; cctx.lineWidth = 1; cctx.strokeRect(X(P.xs0), Z(zTop), X(0) - X(P.xs0), Z(S.zi + P.D) - Z(zTop));
    // kisi miring α dari lantai setinggi h_r, kaki atas dekat dinding kepala
    const a = (isFinite(S.alfa) ? S.alfa : 70) * Math.PI / 180, hr = isFinite(S.hr) ? S.hr : 3, xa = P.xs0 - 0.8, xb = xa - hr / Math.tan(a);
    cctx.strokeStyle = '#2b2f33'; cctx.lineWidth = 2.2; cctx.beginPath(); cctx.moveTo(X(xb), Z(S.zk)); cctx.lineTo(X(xa), Z(S.zk + hr)); cctx.stroke();
    cctx.lineWidth = 1; for (let k = 1; k < 8; k++) { const t = k / 8, xx = xb + (xa - xb) * t, zz = S.zk + hr * t; cctx.beginPath(); cctx.moveTo(X(xx) - 4, Z(zz)); cctx.lineTo(X(xx) + 4, Z(zz)); cctx.stroke(); }
    // garis tekanan di pipa
    if (!P.kosong) { cctx.setLineDash([7, 4]); cctx.strokeStyle = '#0b3d6b'; cctx.lineWidth = 1.6; cctx.beginPath(); for (let k = 0; k <= 60; k++) { const xx = P.xs0 + (d.x1 - P.xs0) * k / 60; const zz = P.hgl(xx, P.Qp * m.f); k ? cctx.lineTo(X(xx), Z(zz)) : cctx.moveTo(X(xx), Z(zz)); } cctx.stroke(); cctx.setLineDash([]); }
    // label
    const tulis = (t, x, y, al, warna) => { cctx.font = '600 12px Segoe UI, Arial'; cctx.textAlign = al || 'left'; cctx.lineJoin = 'round'; cctx.lineWidth = 3.2; cctx.strokeStyle = 'rgba(255,255,255,.92)'; cctx.strokeText(t, x, y); cctx.fillStyle = warna || '#1d2733'; cctx.fillText(t, x, y); };
    if (!P.kosong) tulis(TF('garis tekanan {0} m', fmt(P.hgl(d.x1 - 2, P.Qp * m.f), 2)), X(d.x1) - 8, Z(P.hgl(d.x1 - 2, P.Qp * m.f)) - 7, 'right', '#0b3d6b');
    tulis(TF('kisi {0}°', fmt(a * 180 / Math.PI, 0)), X(xb) - 4, Z(S.zk + hr) - 6, 'right');
    tulis(T('mulut pipa'), X(0) + 6, Z(S.zi + P.D / 2) + 4);
    tulis(TF('pipa RCP D {0} m, penuh bertekanan', fmt(P.D, 2)), X(Math.min(d.x1 - 14, 14)), Z(S.zi + P.D) - 8);
    tulis(TF('lantai kolam masuk +{0}', fmt(S.zk, 2)), X(d.x0) + 6, Z(S.zk) - 6);
    { const xm = d.x1 * 0.62; tulis(T('muka tanah'), X(xm), Z(L0t(xm)) - 8, 'center', '#6d4c41'); }
    if (isFinite(S.zm)) { cctx.setLineDash([3, 3]); cctx.strokeStyle = '#6d4c41'; cctx.lineWidth = 1.2; cctx.beginPath(); cctx.moveTo(X(d.x0), Z(S.zm)); cctx.lineTo(X(xb) - 30, Z(S.zm)); cctx.stroke(); cctx.setLineDash([]);
      { const lebar = X(P.xs0) - X(d.x0) - 14, tp = TF('mercu pelimpah samping +{0} (air masuk dari samping)', fmt(S.zm, 2)); cctx.font = '600 12px Segoe UI, Arial'; tulis(cctx.measureText(tp).width <= lebar ? tp : TF('mercu pelimpah samping +{0}', fmt(S.zm, 2)), X(d.x0) + 6, Z(S.zm) - 6, 'left', '#6d4c41'); } }
    if (P.kosong) { cctx.font = '600 14px Segoe UI, Arial'; cctx.textAlign = 'center'; cctx.fillStyle = '#b3261e'; cctx.fillText(T('Pada kala ulang ini muka sungai belum melewati mercu inlet: floodway belum menerima air.'), V.W / 2, V.pad.t + 24); }
    cctx.restore();
  }
  // potongan melintang pipa: aliran penuh berkembang, ∇·(ν_t ∇u) = −G, u = 0 di dinding, ν_t parabolik (κ·u*·d·(1 − d/R)), lalu diskalakan ke debit Excel
  function pipaMelintangFw() {
    const S = st.ser, F = fwPuncak(), D = S.D, R = D / 2, A = Math.PI * R * R, N = 72, h = D / N, kap = 0.41;
    const Q = F.Qp, V = Q / A, fD = isFinite(S.fD) ? S.fD : 0.0127, us = V * Math.sqrt(fD / 8);
    // dengan τ linear terhadap jari jari dan ν_t = κ·u*·d·(1 − d/R), persamaan momentum memberi u = (u*/κ)·ln(d/z₀) (Prandtl dan von Kármán);
    // z₀ dipilih supaya kecepatan rerata sama dengan V dan V/u* = √(8/f), jadi sebaran konsisten dengan faktor gesek Darcy Excel (Schlichting 1979, bab 20)
    const z0 = R * Math.exp(-(kap * Math.sqrt(8 / fD) + 1.5));
    const u = new Float64Array(N * N), di = new Float64Array(N * N), dalam = new Uint8Array(N * N);
    for (let j = 0; j < N; j++) for (let i = 0; i < N; i++) { const k = j * N + i, y = -R + (i + 0.5) * h, z = R - (j + 0.5) * h, r = Math.hypot(y, z); dalam[k] = r < R ? 1 : 0; const dw = Math.max(1e-6, R - r); di[k] = dw; u[k] = dalam[k] ? Math.max(0, us / kap * Math.log(dw / z0)) : 0; }
    let sm = 0, n = 0, um = 0; for (let k = 0; k < N * N; k++) if (dalam[k]) { sm += u[k]; n++; }
    const sk = n ? V / (sm / n) : 0; for (let k = 0; k < N * N; k++) { u[k] = dalam[k] ? u[k] * sk : NaN; if (u[k] > um) um = u[k]; }
    const g = 9.81, xp = 30, Hp = F.zr - S.hk * Math.pow(Q / S.Qd, 2) - (1.5 + fD * xp / D) * V * V / (2 * g), zInv = S.zi - (S.I || 0.001) * xp;
    return { N, h, R, D, u, di, V, Q, um, fD, us, tau: 1000 * us * us, Sf: fD * V * V / (2 * g * D), Hp, zInv, xp, tw: isFinite(S.tw) ? S.tw : 0.23, Hc: isFinite(S.Hc) ? S.Hc : 2, kosong: F.Qp < 0.05, vSkala: Math.max(0.5, Math.ceil(um * 1.08 * 2) / 2) };
  }
  function gambarCfdPipa() {
    const P = cf.pipa, W = kc.clientWidth, H = kc.clientHeight; gcf.style.display = 'none'; cctx.clearRect(0, 0, W, H);
    const Ro = P.R + P.tw, zG = Ro + 0.75; // titik pusat pipa di z = 0; timbunan di atas pipa dipotong (garis patah), tebalnya ditulis
    const zA = -Ro - 0.45, zB = zG + 0.25, s = Math.min((W - 40) / (4.4 * Ro), (H - 44) / (zB - zA));
    const ox = W / 2, oz = 40 + zB * s; const X = (y) => ox + y * s, Z = (z) => oz - z * s; const yB = (W - ox) / s;
    const isiPola = (gaya) => pola[gaya] || WARNA[gaya];
    const lang = cctx.createLinearGradient(0, 0, 0, H); lang.addColorStop(0, '#dcecf9'); lang.addColorStop(1, '#f4f8fb'); cctx.fillStyle = lang; cctx.fillRect(0, 0, W, H);
    // timbunan dengan tepi atas patah (bukan muka tanah): muka tanah masih setebal timbunan di atas puncak pipa
    cctx.beginPath(); cctx.moveTo(0, H); for (let xx = 0, k = 0; xx <= W + 12; xx += 12, k++) cctx.lineTo(xx, Z(zG) + (k % 2 ? 5 : -5)); cctx.lineTo(W, H); cctx.closePath(); cctx.fillStyle = isiPola('urug'); cctx.fill();
    cctx.strokeStyle = '#6d4c41'; cctx.lineWidth = 1.2; cctx.beginPath(); for (let xx = 0, k = 0; xx <= W + 12; xx += 12, k++) (k ? cctx.lineTo(xx, Z(zG) + (k % 2 ? 5 : -5)) : cctx.moveTo(xx, Z(zG) - 5)); cctx.stroke();
    cctx.fillStyle = isiPola('beton'); cctx.beginPath(); cctx.arc(X(0), Z(0), Ro * s, 0, 7); cctx.fill(); cctx.strokeStyle = '#4a4f55'; cctx.lineWidth = 1; cctx.stroke();
    // medan kecepatan di dalam pipa
    const N = P.N; kanvasMedan.width = N; kanvasMedan.height = N; const mc = kanvasMedan.getContext('2d'); const img = mc.createImageData(N, N);
    for (let k = 0; k < N * N; k++) { const v = P.u[k]; const c = rgbSkala(isNaN(v) ? 0 : Math.max(0, Math.min(1, v / cf.vSkala))); img.data.set([c[0], c[1], c[2], 255], 4 * k); }
    mc.putImageData(img, 0, 0); cctx.save(); cctx.beginPath(); cctx.arc(X(0), Z(0), P.R * s, 0, 7); cctx.clip();
    if (P.kosong) { cctx.fillStyle = WARNA_CFD.udara; cctx.fillRect(X(-P.R), Z(P.R), 2 * P.R * s, 2 * P.R * s); }
    else { cctx.imageSmoothingEnabled = true; cctx.imageSmoothingQuality = 'high'; cctx.drawImage(kanvasMedan, X(-P.R), Z(P.R), 2 * P.R * s, 2 * P.R * s);
      // garis kecepatan sama
      const lk = niceStep(P.um / 6); cctx.strokeStyle = 'rgba(20,20,20,.45)'; cctx.lineWidth = 1; cctx.font = '11px Segoe UI, Arial'; cctx.textAlign = 'center'; cctx.fillStyle = '#1d2733';
      let yl = -1e9; for (let vv = Math.ceil(P.um / lk - 1) * lk; vv >= lk - 1e-9; vv -= lk) { const rr = rKecepatan(P, vv); if (!(rr > 0)) continue; cctx.beginPath(); cctx.arc(X(0), Z(0), rr * s, 0, 7); cctx.stroke();
        const ya = Z(-rr) - 3; if (ya - yl >= 13) { cctx.lineWidth = 3; cctx.strokeStyle = 'rgba(255,255,255,.85)'; cctx.strokeText(fmt(vv, 1), X(0), ya); cctx.fillText(fmt(vv, 1), X(0), ya); cctx.lineWidth = 1; cctx.strokeStyle = 'rgba(20,20,20,.45)'; yl = ya; } } }
    cctx.restore(); cctx.strokeStyle = '#2b2f33'; cctx.lineWidth = 1.4; cctx.beginPath(); cctx.arc(X(0), Z(0), P.R * s, 0, 7); cctx.stroke();
    // tanda aliran menjauhi pembaca (⊗) di pusat
    if (!P.kosong) { const r0 = 9; cctx.strokeStyle = '#1d2733'; cctx.lineWidth = 1.6; cctx.beginPath(); cctx.arc(X(0), Z(0), r0, 0, 7); cctx.moveTo(X(0) - r0 * 0.7, Z(0) - r0 * 0.7); cctx.lineTo(X(0) + r0 * 0.7, Z(0) + r0 * 0.7); cctx.moveTo(X(0) + r0 * 0.7, Z(0) - r0 * 0.7); cctx.lineTo(X(0) - r0 * 0.7, Z(0) + r0 * 0.7); cctx.stroke(); }
    // ukuran dan keterangan
    const tulis = (t, x, y, al, warna) => { cctx.font = '600 12px Segoe UI, Arial'; cctx.textAlign = al || 'left'; cctx.lineJoin = 'round'; cctx.lineWidth = 3.2; cctx.strokeStyle = 'rgba(255,255,255,.92)'; cctx.strokeText(t, x, y); cctx.fillStyle = warna || '#1d2733'; cctx.fillText(t, x, y); };
    cctx.strokeStyle = '#b3261e'; cctx.lineWidth = 1.2; cctx.beginPath(); cctx.moveTo(X(-P.R), Z(-Ro) - 0); cctx.moveTo(X(-P.R), Z(0)); cctx.lineTo(X(P.R), Z(0)); cctx.stroke();
    tulis(TF('D = {0} m', fmt(P.D, 2)), X(P.R) + 8, Z(0) + 4, 'left', '#b3261e');
    tulis(TF('dinding beton {0} m', fmt(P.tw, 2)), X(-Ro) - 8, Z(-Ro * 0.55), 'right');
    cctx.strokeStyle = '#6d4c41'; cctx.lineWidth = 1.2; cctx.setLineDash([4, 3]); cctx.beginPath(); cctx.moveTo(X(-Ro * 1.15), Z(Ro)); cctx.lineTo(X(-Ro * 1.15), Z(zG) + 6); cctx.stroke(); cctx.setLineDash([]);
    tulis(TF('timbunan {0} m sampai muka tanah', fmt(P.Hc, 2)), X(-Ro * 1.15) - 6, Z((Ro + zG) / 2) - 2, 'right', '#6d4c41'); tulis(T('(gambar dipotong)'), X(-Ro * 1.15) - 6, Z((Ro + zG) / 2) + 12, 'right', '#6d4c41');
    if (P.kosong) tulis(T('Pipa kosong: pada kala ulang ini floodway belum menerima air.'), W / 2, 22, 'center', '#b3261e');
    $('cfdInfo').textContent = P.kosong ? T('potongan melintang pipa · tanpa aliran') : TF('potongan melintang pipa · debit {0} m³/s · kecepatan rerata {1} m/s · terbesar di tengah {2} m/s ({3} × rerata)', fmt(P.Q, 2), fmt(P.V, 2), fmt(P.um, 2), fmt(P.um / P.V, 2));
    $('cfdLegenda').innerHTML = '<span><b>' + T('kecepatan searah pipa u (m/s)') + '</b></span><span>0,00<span class="skala"></span>' + fmt(cf.vSkala, 2) + '</span><span><i style="background:#9aa1a8"></i>' + T('dinding pipa beton') + '</span><span><i style="background:#cdb48c"></i>' + T('timbunan tanah') + '</span><span>' + T('⊗ aliran menjauhi pembaca, ke hilir') + '</span>' +
      (P.kosong ? '' : '<span>' + TF('tegangan geser dinding {0} Pa, kemiringan garis tekanan {1} m/km (f = {2})', fmt(P.tau, 1), fmt(P.Sf * 1000, 2), fmt(P.fD, 4)) + '</span>');
    cf.baca = (px, py) => { const y = (px - ox) / s, z = (oz - py) / s, r = Math.hypot(y, z); if (r >= P.R) return null; if (P.kosong) return [T('pipa kosong')];
      const i = Math.floor((y + P.R) / P.h), j = Math.floor((P.R - z) / P.h); const v = P.u[j * P.N + i]; if (!isFinite(v)) return null;
      return [TF('titik {0} m dari pusat pipa', fmt(r, 2)), TF('kecepatan searah pipa u = {0} m/s ({1} × rerata)', fmt(v, 2), fmt(v / P.V, 2)), TF('jarak ke dinding {0} m', fmt(P.R - r, 2)),
        TF('tekanan air ± {0} kPa pada {1} m dari inlet', fmt(9.81 * (P.Hp - (P.zInv + P.R + z)), 1), fmt(P.xp, 0))]; };
    tipCfd();
  }
  // jari jari tempat kecepatan = v (profil hampir simetris putar), dari sel sepanjang sumbu mendatar
  function rKecepatan(P, v) { const N = P.N, j = Math.floor(N / 2); let rr = NaN; for (let i = Math.floor(N / 2); i < N; i++) { const a = P.u[j * N + i], b2 = P.u[j * N + i + 1]; if (isFinite(a) && (!isFinite(b2) || b2 <= v) && a >= v) { const y0 = -P.R + (i + 0.5) * P.h; rr = isFinite(b2) ? y0 + P.h * (a - v) / Math.max(1e-9, a - b2) : y0; break; } } return rr; }
  function catatCfd() {
    const m = cf.m; if (!m || !cf.profil) return;
    const iH = 3, iL = m.NX - 3; cf.riwayat.push([m.T, m.zs[iH], m.zs[iL], cf.dom.Qk * m.f]);
    if (cf.riwayat.length > 3000) cf.riwayat.splice(0, 500);
  }
  function warnaSkala(f) {
    const c1 = [44, 123, 182], c2 = [255, 255, 191], c3 = [215, 25, 28];
    const [a, b2, t] = f < 0.5 ? [c1, c2, f / 0.5] : [c2, c3, (f - 0.5) / 0.5];
    return 'rgb(' + a.map((v, i) => Math.round(v + (b2[i] - v) * t)).join(',') + ')';
  }
  const WARNA_CFD = { bangunan: '#6e7681', tanah: '#c8b08a', lahan: '#a9c48f', udara: '#dcecf7', endapan: '#8b5a2b', buih: '#ffffff' };
  // ---- gambar CFD profil: medan dihaluskan (bilinear), bangunan digambar sama dengan animasi ----
  const kanvasMedan = document.createElement('canvas');
  function nilaiTampil(m, j, i, tp) { const v = m.nilai(j, i, tp); return tp === 3 ? 0.5 + 0.5 * Math.sin(v * Math.PI * 2 * 8) : v; }
  function gambarCfdProfil() {
    const m = cf.m, d = cf.dom; const W = kc.clientWidth, H = kc.clientHeight;
    const tp = Math.min(4, +$('cfdTampil').value);
    const pad = { l: 46, r: 12, t: 30, b: 24 };
    const sx = (W - pad.l - pad.r) / (d.x1 - d.x0), sz = (H - pad.t - pad.b) / (d.z1 - d.z0);
    const cview = { x0: d.x0, x1: d.x1, z0: d.z0, z1: d.z1, W, H, pad, sx, sz, X: (x) => pad.l + (x - d.x0) * sx, Z: (z) => H - pad.b - (z - d.z0) * sz };
    const simpanCtx = ctx, simpanView = view; ctx = cctx; view = cview;
    try {
      cctx.clearRect(0, 0, W, H);
      const lang = cctx.createLinearGradient(0, 0, 0, H); lang.addColorStop(0, '#dcecf9'); lang.addColorStop(1, '#f4f8fb'); cctx.fillStyle = lang; cctx.fillRect(0, 0, W, H);
      // skala warna dari sel basah
      const vals = []; for (let j = 1; j <= m.NZ; j++) for (let i = 1; i <= m.NX; i++) if (m.basah(j, i)) vals.push(nilaiTampil(m, j, i, tp));
      const urut = Float64Array.from(vals).sort(); let mn = urut[0] || 0, mx = urut[urut.length - 1] || 1, med = urut[Math.floor(urut.length / 2)] || 0;
      if (tp === 1 && cf.vSkala) { mn = 0; mx = cf.vSkala; med = mx / 2; } // kecepatan: skala tetap
      const keF = (v) => tp === 3 ? v : (v <= med ? (med > mn ? 0.5 * (v - mn) / (med - mn) : 0.5) : 0.5 + 0.5 * (v - med) / Math.max(1e-12, mx - med));
      // citra medan, sel kering diisi nilai basah terdekat agar tepi halus
      kanvasMedan.width = m.NX; kanvasMedan.height = m.NZ; const mc = kanvasMedan.getContext('2d'); const img = mc.createImageData(m.NX, m.NZ);
      const isi = new Float64Array(m.NX * m.NZ).fill(NaN);
      for (let j = 1; j <= m.NZ; j++) for (let i = 1; i <= m.NX; i++) if (m.basah(j, i)) isi[(j - 1) * m.NX + i - 1] = keF(nilaiTampil(m, j, i, tp));
      for (let ulang = 0; ulang < 4; ulang++) for (let j = 1; j <= m.NZ; j++) for (let i = 1; i <= m.NX; i++) {
        const k = (j - 1) * m.NX + i - 1; if (!isNaN(isi[k])) continue; let t = 0, n = 0;
        for (const [di, dj] of [[1, 0], [-1, 0], [0, 1], [0, -1]]) { const ii = i + di, jj = j + dj; if (ii < 1 || jj < 1 || ii > m.NX || jj > m.NZ) continue; const v = isi[(jj - 1) * m.NX + ii - 1]; if (!isNaN(v)) { t += v; n++; } }
        if (n) isi[k] = t / n;
      }
      for (let k = 0; k < isi.length; k++) { const f = isNaN(isi[k]) ? 0.5 : Math.max(0, Math.min(1, isi[k])); const c = rgbSkala(f); img.data[4 * k] = c[0]; img.data[4 * k + 1] = c[1]; img.data[4 * k + 2] = c[2]; img.data[4 * k + 3] = 255; }
      mc.putImageData(img, 0, 0);
      // daerah air: di antara dasar dan muka air
      const n = 300, xs = [...Array(n + 1)].map((_, k) => d.x0 + (d.x1 - d.x0) * k / n);
      const fq = m.f; const muka = xs.map((x) => { const zz = Math.max(m.o.dasar(x), m.o.muka(x, fq, m.T)), at = cf.fw && m.o.atapLubang ? m.o.atapLubang(x) : null; return at !== null && at !== undefined ? Math.min(zz, at) : zz; }); // floodway: di dalam pipa air dibatasi atap pipa
      cctx.save(); cctx.beginPath(); xs.forEach((x, k) => (k ? cctx.lineTo(view.X(x), view.Z(muka[k])) : cctx.moveTo(view.X(x), view.Z(muka[k]))));
      cctx.lineTo(view.X(d.x1), view.Z(d.z0)); cctx.lineTo(view.X(d.x0), view.Z(d.z0)); cctx.closePath(); cctx.clip();
      cctx.imageSmoothingEnabled = true; cctx.imageSmoothingQuality = 'high';
      cctx.drawImage(kanvasMedan, view.X(d.x0), view.Z(d.z1), (d.x1 - d.x0) * sx, (d.z1 - d.z0) * sz);
      cctx.restore();
      // bangunan, endapan dan tanah sama dengan gambar animasi
      const J = JENIS[tipe(st.b)]; const L = st.geo.L;
      for (const [gaya, a, bw] of J.lapisan) { if (gaya === 'air' || !L[a]) continue; pita(L[a], bw === 'base' ? null : (bw ? L[bw] : null), gaya); } gambarLindungan(st.b); gambarDrain();
      if (cf.fw && cf.fwP) gambarKolamFw(m, cview);
      if (st.b.tipe === 'bendungGerak' && st.bukaPintu) { // bukaan di bawah daun pintu: medan terlihat, daun pintu digambar di atasnya
        const P = st.bukaPintu, zt = Math.min(P.buka, m.o.muka(P.x0 - 0.5, fq, m.T));
        cctx.save(); cctx.beginPath(); cctx.rect(view.X(P.x0), view.Z(zt), (P.x1 - P.x0) * sx, (zt - 0) * sz); cctx.clip();
        cctx.drawImage(kanvasMedan, view.X(d.x0), view.Z(d.z1), (d.x1 - d.x0) * sx, (d.z1 - d.z0) * sz); cctx.restore();
        cctx.fillStyle = '#5b6b7a'; cctx.fillRect(view.X(P.x0) + 2, view.Z(P.buka + P.hg), (P.x1 - P.x0) * sx - 4, view.Z(P.buka) - view.Z(P.buka + P.hg));
      }
      // lubang bendungan: medan terlihat di dalam lubang
      const lub = st.b.jenis === 'bendungan' ? st.lubang : null;
      if (lub) { cctx.save(); cctx.beginPath(); for (let k = 0; k <= 60; k++) { const xx = lub.x0 + (lub.x1 - lub.x0) * k / 60; const zz = Math.max(lub.z0, Math.min(lub.z1, zAt(L.s, xx))); k ? cctx.lineTo(view.X(xx), view.Z(zz)) : cctx.moveTo(view.X(xx), view.Z(zz)); } cctx.lineTo(view.X(lub.x1), view.Z(lub.z0)); cctx.lineTo(view.X(lub.x0), view.Z(lub.z0)); cctx.closePath(); cctx.clip(); cctx.drawImage(kanvasMedan, view.X(d.x0), view.Z(d.z1), (d.x1 - d.x0) * sx, (d.z1 - d.z0) * sz); cctx.restore(); cctx.strokeStyle = '#1d2733'; cctx.beginPath(); for (let k = 0; k <= 60; k++) { const xx = lub.x0 + (lub.x1 - lub.x0) * k / 60; const zz = Math.max(lub.z0, Math.min(lub.z1, zAt(L.s, xx))); k ? cctx.lineTo(view.X(xx), view.Z(zz)) : cctx.moveTo(view.X(xx), view.Z(zz)); } cctx.moveTo(view.X(lub.x0), view.Z(lub.z0)); cctx.lineTo(view.X(lub.x1), view.Z(lub.z0)); cctx.stroke(); }
      // endapan hasil CFD
      cctx.fillStyle = 'rgba(139,90,43,0.85)';
      for (let i = 1; i <= m.NX; i++) if (m.dep[i] > 0.01) { const x = m.x[i]; const zb = m.zb[i]; cctx.fillRect(view.X(x - m.dx / 2), view.Z(zb + m.dep[i]), m.dx * sx + 0.6, m.dep[i] * sz); }
      labelEndapanCfd(m, cview);
      // muka air
      // garis muka air hanya di bagian terbuka (tidak digambar di bawah atap lubang, gorong gorong atau tubuh bendungan)
      cctx.beginPath(); let naik = false; xs.forEach((x, k) => { const at = m.o.atapLubang ? m.o.atapLubang(x) : null; const tutup = (at !== null && at !== undefined && muka[k] >= at - 0.02) || (lub && x > lub.x0 + 0.05 && x < lub.x1 - 0.05 && zAt(L.s, x) > muka[k] - 0.6);
        if (tutup) { naik = false; return; } if (naik) cctx.lineTo(view.X(x), view.Z(muka[k])); else { cctx.moveTo(view.X(x), view.Z(muka[k])); naik = true; } }); cctx.strokeStyle = '#0b4f8a'; cctx.lineWidth = 1.6; cctx.stroke();
      if (['bendung', 'sabo', 'checkdam', 'bendungan'].includes(st.b.jenis) && !(st.b.tipe === 'bendungGerak' && st.bukaPintu && st.bukaPintu.Q >= st.bukaPintu.Qa)) gambarRoller((x) => Math.max(m.o.dasar(x), m.o.muka(x, fq, m.T)));
      // panah arah aliran
      if (tp === 1 || tp === 3) {
        const vmax = Math.max(1e-6, mx); cctx.strokeStyle = 'rgba(25,25,25,.6)'; cctx.lineWidth = 1;
        for (let Y = pad.t + 10; Y < H - pad.b; Y += 22) for (let X = pad.l + 10; X < W - pad.r; X += 30) {
          const x = d.x0 + (X - pad.l) / sx, z = d.z0 + (H - pad.b - Y) / sz; if (z > m.o.muka(x, fq, m.T) - 0.05) continue;
          const v = m.kec(x, z); if (!v) continue; const sp = Math.hypot(v[0], v[1]); if (sp < 1e-4) continue;
          const Lp = Math.min(22, 4 + 16 * sp / vmax); const ang = Math.atan2(-v[1], v[0]); const x1 = X + Math.cos(ang) * Lp, y1 = Y + Math.sin(ang) * Lp;
          cctx.beginPath(); cctx.moveTo(X, Y); cctx.lineTo(x1, y1); cctx.lineTo(x1 - 4 * Math.cos(ang - 0.45), y1 - 4 * Math.sin(ang - 0.45)); cctx.moveTo(x1, y1); cctx.lineTo(x1 - 4 * Math.cos(ang + 0.45), y1 - 4 * Math.sin(ang + 0.45)); cctx.stroke();
        }
      }
      // partikel penanda yang hanyut mengikuti medan kecepatan
      if (cf.partikel.length < 260) for (let k = cf.partikel.length; k < 260; k++) cf.partikel.push(partikelCfdBaru(m, Math.random() < 0.5));
      cctx.strokeStyle = 'rgba(255,255,255,.9)'; cctx.fillStyle = 'rgba(255,255,255,.95)'; cctx.lineWidth = 1.6;
      const kec = cf.jalan ? 1 : 0, fCap = Math.min(1, 2.6 / Math.max(1e-6, 0.045 * (cf.vSkala || mx || 1) * Math.max(sx, sz))); // geser butir per bingkai paling banyak ±2,6 piksel pada kecepatan skala
      cf.dtSim = 0.05 * Math.max(0.4, Math.min(1, 1.5 * fCap)); // waktu simulasi per bingkai: bangunan berarus cepat diputar lebih pelan (paling lambat 1,2 s per detik)
      for (const p of cf.partikel) {
        const v = m.kec(p.x, p.z); if (!v || p.umur > 400) { Object.assign(p, partikelCfdBaru(m, false)); continue; }
        const X0 = view.X(p.x), Z0 = view.Z(p.z); const dtv = 0.045 * kec * fCap * Math.min(4, cf.laju || 1);
        p.x += v[0] * dtv; p.z += v[1] * dtv; p.umur++; p.f = (p.f || 0) + 1; cctx.globalAlpha = Math.max(0, Math.min(1, p.f / 14, (400 - p.umur) / 40)); // muncul dan hilang memudar
        const ekor = Math.min(14, 2 + Math.hypot(v[0] * sx, v[1] * sz) * 0.12), sp = Math.hypot(v[0] * sx, v[1] * sz) || 1;
        cctx.beginPath(); cctx.moveTo(X0, Z0); cctx.lineTo(X0 - v[0] * sx / sp * ekor, Z0 + v[1] * sz / sp * ekor); cctx.stroke(); cctx.beginPath(); cctx.arc(X0, Z0, 1.3, 0, 7); cctx.fill(); cctx.globalAlpha = 1;
        if (p.x > d.x1 - 0.3 || p.z > m.o.muka(p.x, fq, m.T)) Object.assign(p, partikelCfdBaru(m, false));
      }
      // sumbu tinggi
      cctx.fillStyle = '#4a5663'; cctx.font = '11px Segoe UI, Arial'; cctx.textAlign = 'right';
      const lk = niceStep((d.z1 - d.z0) / 5); for (let z = Math.ceil(d.z0 / lk) * lk; z <= d.z1; z += lk) cctx.fillText(fmt(z, lk < 1 ? 1 : 0), pad.l - 6, view.Z(z) + 4);
      cctx.textAlign = 'left'; cctx.fillText(T('← hulu'), pad.l + 4, H - 7); cctx.textAlign = 'right'; cctx.fillText(T('hilir →'), W - pad.r - 4, H - 7);
      const sat = [T('kecepatan |V| (m/s)'), T('konsentrasi sedimen relatif'), T('garis arus (pita selang seling)'), T('vortisitas ζ (1/s)')][tp - 1];
      $('cfdInfo').textContent = T('waktu simulasi') + ' ' + fmt(m.T, 1) + ' s · ' + T('debit masuk') + ' ' + fmt(d.Qk * m.f, cf.fw ? 2 : 1) + ' m³/s · ' + T(cf.fw ? 'muka air kolam masuk' : 'muka air hulu') + ' ' + fmt(m.zs[3], 2) + ' m';
      $('cfdLegenda').innerHTML = '<span><b>' + sat + '</b></span>' + (tp === 3 ? '' : '<span>' + fmt(mn, 2) + '<span class="skala"></span>' + (tp === 1 && cf.vSkala ? '≥ ' : '') + fmt(mx, 2) + ' (' + T('tengah') + ' ' + fmt(med, 2) + ')</span>') +
        (cf.fw ? '<span><i style="background:transparent;border-top:2px dashed #0b3d6b;height:0"></i>' + T('garis tekanan') + '</span>' : '<span><i style="background:#8b5a2b"></i>' + T('endapan') + '</span>') + '<span><i style="background:#fff;border-radius:50%"></i>' + T('partikel air (hanyut mengikuti arus)') + '</span>';
      cf.baca = (px, py) => bacaCfdProfil(m, cview, px, py);
    } finally { ctx = simpanCtx; view = simpanView; }
    gambarGrafikCfd(); tipCfd();
  }
  function partikelCfdBaru(m, acak) {
    for (let c = 0; c < 30; c++) {
      const x = acak ? m.o.x0 + Math.random() * (m.o.x1 - m.o.x0) : m.o.x0 + Math.random() * 0.12 * (m.o.x1 - m.o.x0);
      const zb = m.o.dasar(x), zs = m.o.muka(x, m.f, m.T); if (zs - zb < 0.05) continue;
      const z = zb + (0.05 + 0.9 * Math.random()) * (zs - zb); if (m.kec(x, z)) return { x, z, umur: Math.floor(Math.random() * 100), f: 0 };
    }
    return { x: m.o.x0 + 0.5, z: m.o.dasar(m.o.x0) + 0.2, umur: 0, f: 0 };
  }
  // ---------- angka CFD di titik tetikus ----------
  const PANAH8 = ['→', '↗', '↑', '↖', '←', '↙', '↓', '↘'];
  // u ke hilir, w ke atas di layar (tampak samping: ke atas; tampak atas: ke tebing kiri bila menghadap hilir)
  function barisKecCfd(u, w, atas) {
    const sp = Math.hypot(u, w), a = Math.atan2(w, u) * 180 / Math.PI;
    return [TF('kecepatan |V| = {0} m/s', fmt(sp, 2)) + (sp > 1e-3 ? ' ' + PANAH8[((Math.round(a / 45) % 8) + 8) % 8] : ''),
      TF('u = {0} m/s {1}, {2} = {3} m/s {4}', fmt(Math.abs(u), 2), T(u >= 0 ? 'ke hilir' : 'ke hulu'), atas ? 'v' : 'w', fmt(Math.abs(w), 2), T(atas ? (w >= 0 ? 'ke tebing kiri' : 'ke tebing kanan') : (w >= 0 ? 'ke atas' : 'ke bawah')))];
  }
  function kepalaCfd(x, z, atas) { return atas ? TF('titik {0} m dari tepi kiri, {1} m dari sumbu sungai', fmt(x, 1), fmt(Math.abs(z), 1)) : TF('titik {0} m dari tepi kiri, tinggi {1} m', fmt(x, 1), fmt(z, 2)); }
  function bacaCfdProfil(m, V, px, py) {
    const d = cf.dom, x = d.x0 + (px - V.pad.l) / V.sx, z = d.z0 + (V.H - V.pad.b - py) / V.sz;
    if (x < d.x0 || x > d.x1 || z < d.z0 || z > d.z1) return null;
    const i = Math.max(1, Math.min(m.NX, Math.floor((x - d.x0) / m.dx) + 1)), j = Math.max(1, Math.min(m.NZ, Math.floor((d.z1 - z) / m.dz) + 1));
    const zb = m.o.dasar(x), zs = Math.max(zb, m.o.muka(x, m.f, m.T)), dep = m.dep[i] || 0, kp = kepalaCfd(x - d.x0, z);
    if (z <= zb) { // di dalam endapan penuh (dasar hulu naik) atau tubuh bangunan / tanah
      const L = st.geo.L; if (!L.e || !SEL_KONDISI[st.b.jenis]) return null; const ze = zAt(L.e, x), zd = zAt(L.s, x);
      return ze > zd + 0.05 && z <= ze + 1e-6 && z >= zd - 1e-6 ? [kp, TF('endapan penuh, tebal {0} m di sini', fmt(ze - zd, 2))] : null; }
    if (dep > 0.01 && z < zb + dep) return [kp, TF('endapan hasil CFD, tebal {0} m', fmt(dep, 2))];
    if (z > zs) return [kp, TF('di atas muka air (muka air {0} m)', fmt(zs, 2))];
    const v = m.kec(x, z); if (!v) return null;
    const atp = cf.fw && m.o.atapLubang ? m.o.atapLubang(x) : null;
    if (atp !== null && atp !== undefined) return [kp, ...barisKecCfd(v[0], v[1], false), TF('pipa penuh bertekanan: garis tekanan {0} m, tinggi tekanan {1} m di atas titik ini ({2} kPa)', fmt(zs, 2), fmt(zs - z, 2), fmt(9.81 * (zs - z), 1)), TF('vortisitas {0} 1/s', fmt(m.nilai(j, i, 4), 2))];
    return [kp, ...barisKecCfd(v[0], v[1], false), TF('kedalaman air {0} m, tekanan air ± {1} kPa (hidrostatik)', fmt(zs - zb, 2), fmt(9.81 * (zs - z), 1)),
      TF('konsentrasi sedimen relatif {0}, vortisitas {1} 1/s', fmt(m.nilai(j, i, 2), 2), fmt(m.nilai(j, i, 4), 2))];
  }
  function bacaCfdSel(m, atas, pad, cw, ch, px, py) {
    const NX = atas ? CFD.MX : CFD.NX, NZ = atas ? CFD.MY : CFD.NZ, i = Math.floor((px - pad) / cw) + 1, j = Math.floor((py - pad) / ch) + 1;
    if (i < 1 || j < 1 || i > NX || j > NZ) return null;
    const k = m.idx(j, i), s = m.sel(j, i, 1);
    if (atas) {
      const A = m.A; if (s.j !== 'air') return null; const x = (px - pad) / cw * A.dx, y = A.W / 2 - (py - pad) / ch * A.dy;
      return [kepalaCfd(x, y, true), ...barisKecCfd(m.u[k], m.v[k], true), TF('kedalaman rerata {0} m (dari tampak samping)', fmt(m.hx[i], 2)),
        +$('cfdTampil').value === 5 ? TF('konsentrasi sedimen relatif {0}, endapan {1} m (dipercepat faktor morfologi 200)', fmt(m.C[k], 2), fmt(m.E[k], 2)) : TF('konsentrasi sedimen relatif {0}', fmt(m.C[k], 2))];
    }
    const S = m.S, x = (px - pad) / cw * S.dx, z = S.ztop - (py - pad) / ch * S.dz, kp = kepalaCfd(x, z);
    if (s.j === 'bangunan' || s.j === 'tanah') return null;
    if (s.j === 'udara') return [kp, TF('di atas muka air (muka air {0} m)', fmt(m.zs[i], 2))];
    if (s.j === 'endapan') return [kp, TF('endapan hasil CFD, tebal {0} m', fmt(m.dep[i], 2))];
    return [kp, ...barisKecCfd(m.u[k], m.w[k], false), TF('kedalaman air {0} m, tekanan air ± {1} kPa (hidrostatik)', fmt(m.zs[i] - m.zb[i], 2), fmt(9.81 * Math.max(0, m.zs[i] - z), 1)),
      TF('konsentrasi sedimen relatif {0}, vortisitas {1} 1/s', fmt(m.C[k], 2), fmt(m.zeta[k], 2))];
  }
  // kotak angka diperbarui tiap gambar, jadi angkanya ikut berubah saat CFD berjalan
  function tipCfd() {
    const tip = $('cfdTip'), p = cf.tikus; const isi = p && cf.baca ? cf.baca(p.x, p.y) : null;
    if (!isi) { tip.hidden = true; return; }
    tip.innerHTML = '<b>' + esc(isi[0]) + '</b><br>' + isi.slice(1).map(esc).join('<br>'); tip.hidden = false;
    const W = kc.clientWidth, H = kc.clientHeight;
    tip.style.left = Math.max(2, Math.min(p.x + 14, W - tip.offsetWidth - 4)) + 'px'; tip.style.top = (p.y + 16 + tip.offsetHeight > H ? Math.max(2, p.y - tip.offsetHeight - 10) : p.y + 16) + 'px';
  }
  kc.addEventListener('mousemove', (ev) => { const r = kc.getBoundingClientRect(); cf.tikus = { x: ev.clientX - r.left, y: ev.clientY - r.top }; tipCfd(); });
  kc.addEventListener('mouseleave', () => { cf.tikus = null; tipCfd(); });
  // endapan sabo dan checkdam: kemiringan I_d dan panjang L_d dari Excel (03 langkah G, 04 langkah 1), untuk keterangan di gambar CFD
  function barisA(S, awal) { const g = window.WB[S] || []; for (let r = 0; r < g.length; r++) { const a = g[r] && g[r][0]; if (typeof a === 'string' && a.startsWith(awal)) return r; } return -1; }
  function endapanExcel(b) {
    if (b.jenis === 'checkdam') { const rI = barisA('04_CHECKDAM', 'Kemiringan dasar rerata'), rH = barisA('04_CHECKDAM', 'Tinggi efektif checkdam'); if (rI < 0 || rH < 0) return null;
      const I0 = num(book.get('04_CHECKDAM', rI, 2)), H = num(book.get('04_CHECKDAM', rH, 2)), Id = I0 / 2; return { Id, Ld: H / Math.max(1e-6, I0 - Id) }; }
    if (b.jenis !== 'sabo') return null;
    const rI = barisA('03_SABO', 'Kemiringan endapan rencana'), rL = barisA('03_SABO', 'Panjang endapan ke hulu'); if (rI < 0 || rL < 0) return null;
    const g = window.WB['03_SABO']; let rU = rI; while (rU > 0 && !(g[rU] && g[rU][0] === 'Uraian')) rU--; const c = (g[rU] || []).indexOf(b.id); if (c < 2) return null;
    return { Id: num(book.get('03_SABO', rI, c)), Ld: num(book.get('03_SABO', rL, c)) };
  }
  // keterangan endapan di gambar CFD tampak samping
  function labelEndapanCfd(m, V) {
    const b = st.b, kd = SEL_KONDISI[b.jenis]; if (!kd) return;
    const kond = st.kondisi[b.id] || String(book.A(kd[0], kd[1]) || 'penuh'), L = st.geo.L, d = cf.dom, nama = T(b.jenis === 'sabo' ? 'sabo' : 'checkdam');
    const tulis = (baris, X0, Y0, warna, garis) => { cctx.font = '600 12px Segoe UI, Arial'; cctx.textAlign = 'left'; cctx.lineJoin = 'round';
      baris.forEach((t, k) => { cctx.lineWidth = 3.2; cctx.strokeStyle = garis; cctx.strokeText(t, X0, Y0 + k * 15); cctx.fillStyle = warna; cctx.fillText(t, X0, Y0 + k * 15); }); };
    if (kond === 'penuh' && L.e) {
      const E = endapanExcel(b); const x = d.x0 + 0.04 * (d.x1 - d.x0), ze = zAt(L.e, x), zs = zAt(L.s, x); if (!(ze > zs + 0.3)) return;
      const t = [TF('Endapan penuh: setinggi mercu di muka hulu {0},', nama), E ? TF('menipis ke hulu dengan kemiringan I_d = {0} (½ I₀),', fmt(E.Id, 3)) : T('menipis ke hulu,'),
        E ? TF('panjang ± {0} m, jadi ujungnya di luar gambar ←', fmt(E.Ld, 0)) : T('ujungnya di luar gambar ←')];
      tulis(t, V.X(x), Math.min(V.Z(zs) - 50, V.Z(ze) + 18), '#fff', 'rgba(60,35,10,.9)');
    } else if (kond === 'baru') {
      let iM = 0; for (let i = 1; i <= m.NX; i++) if ((m.dep[i] || 0) > (m.dep[iM] || 0)) iM = i; if (!(m.dep[iM] > 0.02)) return;
      const x = Math.max(d.x0 + 0.03 * (d.x1 - d.x0), m.x[iM] - 1), zb = m.zb[iM] + m.dep[iM];
      tulis([T('Endapan mulai di bagian hulu genangan: sedimen kasar mengendap lebih dulu'), TF('saat aliran melambat, lalu maju ke arah {0} dari banjir ke banjir sampai penuh', nama)], V.X(x), V.Z(zb) - 26, '#4a2c0f', 'rgba(255,255,255,.92)');
    }
  }
  const PALET_CFD = [[49, 54, 149], [69, 117, 180], [116, 173, 209], [171, 217, 233], [255, 255, 191], [254, 224, 144], [253, 174, 97], [244, 109, 67], [215, 48, 39], [165, 0, 38]]; // RdYlBu 10 kelas: biru (lambat) ke merah tua (cepat)
  function rgbSkala(f) { const n = PALET_CFD.length - 1, x = Math.max(0, Math.min(1, f)) * n, k = Math.min(n - 1, Math.floor(x)), t = x - k, a = PALET_CFD[k], b2 = PALET_CFD[k + 1]; return a.map((v, i) => Math.round(v + (b2[i] - v) * t)); }
  // grafik muka air hulu dan hilir terhadap waktu simulasi CFD
  const gcf = $('grafikCfd'), gcctx = gcf.getContext('2d');
  function gambarGrafikCfd() {
    const r = window.devicePixelRatio || 1; if (gcf.width !== gcf.clientWidth * r) { gcf.width = gcf.clientWidth * r; gcf.height = gcf.clientHeight * r; gcctx.setTransform(r, 0, 0, r, 0, 0); }
    const W = gcf.clientWidth, H = gcf.clientHeight; gcctx.clearRect(0, 0, W, H); const R = cf.riwayat; if (!cf.profil || R.length < 2) { gcf.style.display = 'none'; return; } gcf.style.display = '';
    const pad = { l: 46, r: 46, t: 16, b: 22 }; const t0 = R[0][0], t1 = R[R.length - 1][0];
    const zs = R.flatMap((x) => [x[1], x[2]]); let zmn = Math.min(...zs), zmx = Math.max(...zs); if (zmx - zmn < 0.2) { zmx += 0.1; zmn -= 0.1; }
    const qmx = Math.max(...R.map((x) => x[3])) * 1.05 || 1;
    const X = (t) => pad.l + (t - t0) / Math.max(1e-6, t1 - t0) * (W - pad.l - pad.r); const Y = (z) => H - pad.b - (z - zmn) / (zmx - zmn) * (H - pad.t - pad.b); const YQ = (q) => H - pad.b - q / qmx * (H - pad.t - pad.b);
    gcctx.font = '11px Segoe UI, Arial'; gcctx.fillStyle = '#4a5663'; gcctx.textAlign = 'right';
    const lk = niceStep((zmx - zmn) / 3); for (let z = Math.ceil(zmn / lk) * lk; z <= zmx; z += lk) { gcctx.fillText(fmt(z, lk < 1 ? 2 : 1), pad.l - 5, Y(z) + 4); gcctx.strokeStyle = '#eef1f4'; gcctx.beginPath(); gcctx.moveTo(pad.l, Y(z)); gcctx.lineTo(W - pad.r, Y(z)); gcctx.stroke(); }
    gcctx.textAlign = 'left'; const lq = niceStep(qmx / 3); for (let q = 0; q <= qmx; q += lq) gcctx.fillText(fmt(q, 0), W - pad.r + 5, YQ(q) + 4);
    gcctx.textAlign = 'center'; gcctx.fillText(fmt(t0, 0) + ' s', pad.l, H - 6); gcctx.fillText(fmt(t1, 0) + ' s', W - pad.r, H - 6);
    const garisG = (k, f, warna, put) => { gcctx.beginPath(); R.forEach((x, i) => (i ? gcctx.lineTo(X(x[0]), f(x[k])) : gcctx.moveTo(X(x[0]), f(x[k])))); gcctx.strokeStyle = warna; gcctx.lineWidth = 2; gcctx.setLineDash(put || []); gcctx.stroke(); gcctx.setLineDash([]); };
    garisG(3, YQ, '#9aa1a8', [4, 3]); garisG(1, Y, '#0372c2'); garisG(2, Y, '#e65100');
    // angka: tanpa tetikus nilai saat ini (ujung kanan), dengan tetikus nilai pada waktu yang ditunjuk (garis tegak dan titik)
    let ih = R.length - 1; const gt = cf.gTikus;
    if (gt !== null && gt !== undefined && gt >= pad.l - 6 && gt <= W - pad.r + 6) {
      const tt = t0 + (gt - pad.l) / Math.max(1, W - pad.l - pad.r) * (t1 - t0); let bd = Infinity; R.forEach((x, i) => { const dd = Math.abs(x[0] - tt); if (dd < bd) { bd = dd; ih = i; } });
      const Xh = X(R[ih][0]); gcctx.strokeStyle = 'rgba(29,39,51,.45)'; gcctx.lineWidth = 1; gcctx.beginPath(); gcctx.moveTo(Xh, pad.t); gcctx.lineTo(Xh, H - pad.b); gcctx.stroke();
      const tl = 't = ' + fmt(R[ih][0], 1) + ' s'; gcctx.font = '600 11px Segoe UI, Arial'; const tw = gcctx.measureText(tl).width + 8, tx = Math.max(pad.l - 20, Math.min(W - pad.r + 20 - tw, Xh - tw / 2));
      gcctx.fillStyle = '#fff'; gcctx.fillRect(tx, H - 18, tw, 16); gcctx.fillStyle = '#1d2733'; gcctx.textAlign = 'left'; gcctx.fillText(tl, tx + 4, H - 6);
    }
    const r0 = R[ih];
    for (const [k, f, w] of [[3, YQ, '#9aa1a8'], [2, Y, '#e65100'], [1, Y, '#0372c2']]) { gcctx.beginPath(); gcctx.arc(X(r0[0]), f(r0[k]), 4, 0, 7); gcctx.fillStyle = w; gcctx.fill(); gcctx.lineWidth = 2; gcctx.strokeStyle = '#fff'; gcctx.stroke(); }
    gcctx.textAlign = 'left'; let lx = pad.l + 8;
    const ng = cf.namaGrafik ? cf.namaGrafik.map((t) => t.replace(/ \(m\)$/, '')) : ['muka air hulu', 'muka air hilir'];
    for (const [n, v, w, put] of [[T(ng[0]), fmt(r0[1], 2) + ' m', '#0372c2'], [T(ng[1]), fmt(r0[2], 2) + ' m', '#e65100'], [T('debit masuk'), fmt(r0[3], cf.fw ? 2 : 1) + ' m³/s', '#9aa1a8', 1]]) {
      gcctx.fillStyle = w; if (put) { gcctx.fillRect(lx, pad.t - 10, 5, 3); gcctx.fillRect(lx + 9, pad.t - 10, 5, 3); } else gcctx.fillRect(lx, pad.t - 10, 14, 3); lx += 18;
      gcctx.font = '11px Segoe UI, Arial'; gcctx.fillStyle = '#4a5663'; gcctx.fillText(n, lx, pad.t - 5); lx += gcctx.measureText(n + ' ').width;
      gcctx.font = '600 11px Segoe UI, Arial'; gcctx.fillStyle = '#1d2733'; gcctx.fillText(v, lx, pad.t - 5); lx += gcctx.measureText(v).width + 18;
    }
    gcctx.font = '11px Segoe UI, Arial'; gcctx.fillStyle = '#4a5663'; gcctx.fillText(T('(debit pada sumbu kanan)'), lx, pad.t - 5);
  }
  gcf.addEventListener('mousemove', (ev) => { const r = gcf.getBoundingClientRect(); cf.gTikus = ev.clientX - r.left; gambarGrafikCfd(); });
  gcf.addEventListener('mouseleave', () => { cf.gTikus = null; gambarGrafikCfd(); });
  function gambarCfd() {
    if (st.b && st.b.jenis === 'mangrove') return;
    if (cf.pipa) { gambarCfdPipa(); return; }
    if (cf.profil && cf.m) { gambarCfdProfil(); return; }
    gcf.style.display = 'none';
    const m = cf.m; if (!m) return;
    const W = kc.clientWidth, H = kc.clientHeight; cctx.clearRect(0, 0, W, H);
    const tampil = +$('cfdTampil').value; const atas = cf.atas;
    const NX = atas ? CFD.MX : CFD.NX, NZ = atas ? CFD.MY : CFD.NZ;
    const tp = !atas && tampil === 5 ? 1 : tampil;
    const sel = []; const vals = [];
    for (let j = 1; j <= NZ; j++) for (let i = 1; i <= NX; i++) { const s = m.sel(j, i, tp); sel.push(s); if (s.j === 'air') vals.push(s.v); }
    const urut = Float64Array.from(vals).sort(); let mn = urut[0] || 0, mx = urut[urut.length - 1] || 1, med = urut[Math.floor(urut.length / 2)] || 0;
    if (tp === 1 && cf.vSkala) { mn = 0; mx = cf.vSkala; med = mx / 2; } // kecepatan: skala tetap
    // skala gambar sebanding (meter sama besar ke kanan dan ke atas, dibatasi agar tetap terbaca)
    const pad = 4; const pw = W - 2 * pad, ph = H - 2 * pad;
    const cw = pw / NX, ch = ph / NZ;
    // medan air dihaluskan (bilinear), sel bukan air digambar di atasnya
    const isi = new Float64Array(NX * NZ).fill(NaN);
    sel.forEach((s2, k2) => { if (s2.j === 'air') isi[k2] = tp === 3 ? s2.v : (s2.v <= med ? (med > mn ? 0.5 * (s2.v - mn) / (med - mn) : 0.5) : 0.5 + 0.5 * (s2.v - med) / Math.max(1e-12, mx - med)); });
    for (let ulang = 0; ulang < 3; ulang++) for (let j = 1; j <= NZ; j++) for (let i = 1; i <= NX; i++) {
      const k2 = (j - 1) * NX + i - 1; if (!isNaN(isi[k2])) continue; let t = 0, n = 0;
      for (const [di, dj] of [[1, 0], [-1, 0], [0, 1], [0, -1]]) { const ii = i + di, jj = j + dj; if (ii < 1 || jj < 1 || ii > NX || jj > NZ) continue; const v = isi[(jj - 1) * NX + ii - 1]; if (!isNaN(v)) { t += v; n++; } }
      if (n) isi[k2] = t / n;
    }
    kanvasMedan.width = NX; kanvasMedan.height = NZ; const mc = kanvasMedan.getContext('2d'); const img = mc.createImageData(NX, NZ);
    for (let k2 = 0; k2 < isi.length; k2++) { const c = rgbSkala(isNaN(isi[k2]) ? 0.5 : Math.max(0, Math.min(1, isi[k2]))); img.data.set([c[0], c[1], c[2], 255], 4 * k2); }
    mc.putImageData(img, 0, 0); cctx.imageSmoothingEnabled = true; cctx.imageSmoothingQuality = 'high';
    cctx.drawImage(kanvasMedan, pad, pad, pw, ph);
    if (!atas) {
      // tampak samping Excel: dasar, bangunan, udara dan endapan sebagai bidang halus (bukan kotak sel)
      const S = m.S; const X = (x) => pad + x / S.dx * cw, Z = (z) => pad + (S.ztop - z) / S.dz * ch;
      const xs = [0]; for (let i = 1; i <= NX; i++) xs.push(m.x[i]); xs.push(S.Lx);
      const zbA = (i) => m.zb[Math.max(1, Math.min(NX, i))], zsA = (i) => m.zs[Math.max(1, Math.min(NX, i))];
      const poli = (atasF, bawahZ, warna) => { cctx.beginPath(); xs.forEach((x, k2) => { const z = atasF(k2); k2 ? cctx.lineTo(X(x), Z(z)) : cctx.moveTo(X(x), Z(z)); }); cctx.lineTo(X(S.Lx), Z(bawahZ)); cctx.lineTo(X(0), Z(bawahZ)); cctx.closePath(); cctx.fillStyle = warna; cctx.fill(); };
      poli((k2) => zsA(k2), S.ztop + S.dz, WARNA_CFD.udara);
      poli((k2) => zbA(k2), S.zbot - S.dz, WARNA_CFD.tanah);
      cctx.save(); cctx.beginPath(); cctx.rect(X(S.xu - S.dx), 0, X(S.xt + S.Ls + 3 * S.dx) - X(S.xu - S.dx), kc.clientHeight); cctx.clip(); poli((k2) => zbA(k2), S.zbot - S.dz, WARNA_CFD.bangunan); cctx.restore();
      if (S.bo > 0) { // tubuh di atas lubang/pipa: bidang halus dari garis puncak tubuh (bukan kotak sel), dipotong di batas atas gambar
        const zo = S.hn + S.bo, trT = (x) => Math.min(S.ztop + S.dz, x < S.xu ? -99 : x < S.xu + S.mu * S.Hb ? (x - S.xu) / Math.max(S.mu, 1e-6) : x <= S.xc2 ? S.Hb : S.Hb - (x - S.xc2) / Math.max(S.md, 1e-6));
        const xa = S.xu + S.mu * zo, xb = S.xc2 + S.md * Math.max(0, S.Hb - zo); const n = 80; cctx.beginPath(); cctx.moveTo(X(xa), Z(zo));
        for (let k = 0; k <= n; k++) { const x = xa + (xb - xa) * k / n; cctx.lineTo(X(x), Z(Math.max(zo, trT(x)))); } cctx.lineTo(X(xb), Z(zo)); cctx.closePath(); cctx.fillStyle = WARNA_CFD.bangunan; cctx.fill();
        cctx.font = '600 12px Segoe UI, Arial'; cctx.textAlign = 'center'; cctx.fillStyle = '#fff'; cctx.fillText(T('lubang / pipa') + ' ' + fmt(S.bo, 2) + ' m', X((xa + xb) / 2), Z(zo + 0.3 * (Math.min(S.Hb, S.ztop) - zo)));
      }
      const tutup = (k2) => { if (!(S.bo > 0)) return false; const x = xs[k2]; return x > S.xu + S.mu * (S.hn + S.bo) && x < S.xc2 + S.md * Math.max(0, S.Hb - S.hn - S.bo); };
      cctx.fillStyle = WARNA_CFD.endapan; for (let i = 1; i <= NX; i++) if (m.dep[i] > 0.005) cctx.fillRect(X(m.x[i] - S.dx / 2), Z(zbA(i) + Math.min(m.dep[i], 0.5 * (zsA(i) - zbA(i)))), cw + 0.6, Math.min(m.dep[i], 0.5 * (zsA(i) - zbA(i))) / S.dz * ch);
      { // lapisan air tipis (mis. di saluran peluncur pelimpah saat banjir kecil) lebih tipis dari satu sel: tetap digambar minimal 3 px supaya alirannya terlihat, bukan rongga kosong
        const fp = 3, cF = rgbSkala(tp === 1 ? 0.92 : 0.5); cctx.strokeStyle = 'rgba(' + cF[0] + ',' + cF[1] + ',' + cF[2] + ',0.95)'; cctx.lineWidth = fp; cctx.lineCap = 'round'; cctx.beginPath(); let on = false;
        for (let i = 1; i <= NX; i++) { const d = (zsA(i) - zbA(i)) / S.dz * ch; if (d > 0.05 && d < fp && !tutup(i)) { const x = X(m.x[i]), z = Z(zbA(i)) - fp / 2; if (on) cctx.lineTo(x, z); else cctx.moveTo(x, z); on = true; } else on = false; }
        cctx.stroke(); cctx.lineCap = 'butt'; }
      cctx.beginPath(); let naik = false; xs.forEach((x, k2) => { if (tutup(k2)) { naik = false; return; } if (naik) cctx.lineTo(X(x), Z(zsA(k2))); else { cctx.moveTo(X(x), Z(zsA(k2))); naik = true; } }); cctx.strokeStyle = '#0b4f8a'; cctx.lineWidth = 1.5; cctx.stroke();
    } else {
      // tampak atas: tebing sebagai bidang halus, pilar sebagai persegi
      const A = m.A; const X = (x) => pad + x / A.dx * cw, Y = (y) => pad + (A.W / 2 - y) / A.dy * ch;
      const xs = [0]; for (let i = 1; i <= NX; i++) xs.push(m.x[i]); xs.push(A.Lx); const hw = (k2) => m.hw[Math.max(1, Math.min(NX, k2))];
      for (const tanda of [1, -1]) { cctx.beginPath(); xs.forEach((x, k2) => (k2 ? cctx.lineTo(X(x), Y(tanda * hw(k2))) : cctx.moveTo(X(x), Y(tanda * hw(k2))))); cctx.lineTo(X(A.Lx), Y(tanda * A.W)); cctx.lineTo(X(0), Y(tanda * A.W)); cctx.closePath(); cctx.fillStyle = WARNA_CFD.lahan; cctx.fill(); }
      let k = 0; for (let j = 1; j <= NZ; j++) for (let i = 1; i <= NX; i++, k++) { if (m.gk[k] !== 6) continue; cctx.fillStyle = WARNA_CFD.bangunan; cctx.fillRect(pad + (i - 1) * cw, pad + (j - 1) * ch, cw + 0.6, ch + 0.6); }
      cctx.fillStyle = WARNA_CFD.bangunan; cctx.fillRect(X(A.xs), Y(A.Bs / 2), A.Lp / A.dx * cw, 3); cctx.fillRect(X(A.xs), Y(-A.Bs / 2) - 3, A.Lp / A.dx * cw, 3);
    }
    // panah arah aliran
    if (tp === 1) {
      const U = m.u, V = atas ? m.v : m.w; const vmax = Math.max(mx, 1e-6); const lang = atas ? 4 : 4;
      cctx.strokeStyle = 'rgba(20,20,20,.55)'; cctx.lineWidth = 1;
      for (let j = 2; j < NZ; j += 2) for (let i = 2; i < NX; i += lang) {
        const kk = (j - 1) * NX + (i - 1); if (sel[kk].j !== 'air') continue;
        const ux = U[kk] / vmax, uy = -V[kk] / vmax; const L = Math.min(cw * lang * 0.9, 3 + 14 * Math.hypot(ux, uy));
        const ang = Math.atan2(uy, ux); /* v dan w positif = ke atas layar (tampak atas: ke tebing kiri) */ const x0 = pad + (i - 0.5) * cw, y0 = pad + (j - 0.5) * ch;
        const x1 = x0 + Math.cos(ang) * L, y1 = y0 + Math.sin(ang) * L;
        cctx.beginPath(); cctx.moveTo(x0, y0); cctx.lineTo(x1, y1); cctx.lineTo(x1 - 3 * Math.cos(ang - 0.5), y1 - 3 * Math.sin(ang - 0.5)); cctx.moveTo(x1, y1); cctx.lineTo(x1 - 3 * Math.cos(ang + 0.5), y1 - 3 * Math.sin(ang + 0.5)); cctx.stroke();
      }
    }
    const sat = ['kecepatan |V| (m/s)', 'konsentrasi sedimen relatif', 'garis arus (pita selang seling)', 'vortisitas ζ (1/s)', 'tebal endapan (m)'][tp - 1];
    $('cfdInfo').textContent = T('waktu simulasi') + ' ' + fmt(m.T, 1) + ' s · ' + m.langkah + ' ' + T('langkah') + (m.f !== undefined ? ' · ' + T('debit masuk') + ' ' + fmt(m.S.Q * m.f, 1) + ' m³/s' : ' · ' + T('debit') + ' ' + fmt(m.S.Q, 1) + ' m³/s');
    const leg = (atas ? ['bangunan', 'lahan'] : ['bangunan', 'tanah', 'endapan', 'udara']).map((x) => '<span><i style="background:' + WARNA_CFD[x] + '"></i>' + T({ bangunan: 'bangunan', tanah: 'dasar sungai', lahan: 'tebing dan lahan', udara: 'udara', endapan: 'endapan' }[x]) + '</span>').join('');
    $('cfdLegenda').innerHTML = '<span><b>' + sat + '</b></span>' + (tp === 3 ? '' : '<span>' + fmt(mn, 2) + '<span class="skala"></span>' + (tp === 1 && cf.vSkala ? '≥ ' : '') + fmt(mx, 2) + ' (' + T('tengah') + ' ' + fmt(med, 2) + ')</span>') + leg +
      (atas ? '<span>aliran dari kiri ke kanan</span>' : '<span>hulu di kiri</span>');
    cf.baca = (px, py) => bacaCfdSel(m, atas, pad, cw, ch, px, py); tipCfd();
  }
  function cfdLangkah(dtMs) {
    if (st.b && st.b.jenis === 'mangrove') return;
    if (!cf.m) return; const fb = Math.max(1, Math.min(4, (dtMs || 16.7) / 16.7)); // bingkai lambat: langkah ditambah agar waktu simulasi per detik tetap
    if (cf.jalan) { const L = cf.laju || 1, batas = L >= 8 ? 70 : L >= 4 ? 55 : L >= 2 ? 40 : 28, p0 = performance.now(); // kecepatan putar: lebih banyak langkah per bingkai, hasil tiap langkah sama
      if (cf.profil) { const t0 = cf.m.T; let n = 0; while ((n < 2 || cf.m.T - t0 < (cf.dtSim || 0.05) * L * fb) && n < 10 * L * fb && performance.now() - p0 < batas) { cf.m.langkahWaktu(); catatCfd(); n++; } } else for (let n = 0; n < Math.round(4 * L * fb) && (n < 4 || performance.now() - p0 < batas); n++) { cf.m.langkahWaktu(); catatCfd(); } }
    if (cf.jalan || cf.profil) gambarCfd(); // partikel tetap digambar
    lajuNyataCfd();
  }
  // kecepatan nyata CFD dibanding 1× (komputer lambat tidak sanggup menghitung semua langkah 8× dalam satu bingkai)
  function lajuNyataCfd() {
    const el = $('cfdLajuNyata'), m = cf.m, L = cf.laju || 1, kini = performance.now(); if (!el || !m) return;
    const u = cf.ukurLaju; if (!cf.jalan || L === 1 || !u || u.m !== m || u.L !== L || m.T < u.T0) { cf.ukurLaju = { m, L, t0: kini, T0: m.T }; if (!cf.jalan || L === 1) el.textContent = ''; return; }
    if (kini - u.t0 < 1500) return;
    const nominal = cf.profil ? 60 * (cf.dtSim || 0.05) : 240 * m.T / Math.max(1, m.langkah), r = (m.T - u.T0) / ((kini - u.t0) / 1000) / nominal / L;
    el.textContent = r < 0.85 ? TF('nyata ≈ {0}× (dibatasi kecepatan komputer)', fmt(r * L, 1)) : ''; cf.ukurLaju = { m, L, t0: kini, T0: m.T };
  }
  $('cfdPutar').onclick = () => { cf.jalan = !cf.jalan; $('cfdPutar').textContent = T(cf.jalan ? '❚❚ Jeda CFD' : '▶ Jalankan CFD'); };
  $('cfdLaju').onchange = (e) => { cf.laju = +e.target.value; };
  $('cfdUlang').onclick = () => sibuk('Menyiapkan CFD…', cfdSiapkan);
  for (const id of ['cfdTampak', 'cfdDin', 'cfdBagian']) $(id).onchange = () => sibuk('Menyiapkan CFD…', cfdSiapkan);
  $('cfdTampil').onchange = () => gambarCfd();

  // ---------- daftar dan peta ----------
  function statusBangunan(b) { if (b.jenis === 'mangrove') return statusMangrove(b); pasang(b); const k = KARTU[tipe(b)]; if (k.status) return String(book.A(D, 'C' + k.status));
    const S = '14_RINGKASAN_CEK', g = window.WB[S]; const [lem, pre] = b.cek; const pres = [].concat(pre); let n = 0, m = 0;
    for (let r = 5; r < g.length; r++) { if (book.get(S, r, 1) !== lem) continue; const d = String(book.get(S, r, 2)); if (!pres.some((q) => d.startsWith(q))) continue; n++; if (book.get(S, r, 4) === 'YA') m++; }
    return m ? m + ' DARI ' + n + ' CEK PERLU TINDAKAN' : 'SEMUA ' + n + ' CEK AMAN'; }
  const cacheStatus = {};
  function daftarStatus() {
    // status tiap bangunan hanya dihitung ulang bila masukannya berubah (hitung ulang semua bangunan lambat)
    const aktif = st.b; let dipasang = false;
    document.querySelectorAll('#daftar li').forEach((li) => {
      const b = BANGUNAN.find((x) => x.id === li.dataset.id);
      const kunci = JSON.stringify([st.selisih[b.id] || {}, st.u17 || {}, st.kondisi[b.id] || '', (st.jar || {})[b.id] || {}, (st.bish || {})[b.id] || {}]);
      let s; if (b.jenis === 'mangrove') s = statusMangrove(b); else if (cacheStatus[b.id] && cacheStatus[b.id].k === kunci) s = cacheStatus[b.id].s; else { s = statusBangunan(b); cacheStatus[b.id] = { k: kunci, s }; dipasang = true; }
      const ok = /^SEMUA/.test(s); const lc = li.querySelector('.lencana'); lc.className = 'lencana ' + (ok ? 'aman' : 'awas');
      lc.textContent = ok ? T('aman') : TF('{0} perlu tindakan', s.replace(/ CEK PERLU TINDAKAN/, '').toLowerCase().replace(' dari ', LANG === 'en' ? ' of ' : ' dari '));
    });
    if (aktif && dipasang && aktif.jenis !== 'mangrove') pasang(aktif);
  }
  let dasAktif = 'Latuppa'; const batasDas = {}; let lapisDas = {};
  function tampilHalaman(h) { // 'beranda' | 'kalkulator' | 'tata'
    $('beranda').hidden = h !== 'beranda'; $('kalkulator').hidden = h !== 'kalkulator'; $('tata').hidden = h !== 'tata'; document.body.classList.toggle('di-beranda', h === 'beranda');
    document.querySelectorAll('#dasTab > button[data-das]').forEach((x) => x.classList.toggle('aktif', h === 'tata' ? x.dataset.das === dasAktif : x.dataset.das === h));
  }
  function tampilBeranda(ya) { idAktif = null; tampilHalaman(ya ? 'beranda' : 'tata'); }
  function pilihDas(d) {
    berhenti(); const pindah = d !== dasAktif || !st.b; dasAktif = d; tampilBeranda(false);
    $('namaDas').textContent = d; sorotDas();
    sibuk('Membuka bangunan dan menghitung ulang…', () => {
      if (peta) { peta.invalidateSize(); if (batasDas[d]) peta.fitBounds(batasDas[d].pad(0.08)); }
      isiDaftar(); bukaBangunan(pindah ? BANGUNAN.find((x) => x.das === d) : st.b);
    });
  }
  document.querySelectorAll('#dasTab > button[data-das]').forEach((bt) => {
    bt.onclick = () => { if (bt.dataset.das === 'beranda') { berhenti(); tampilBeranda(true); window.scrollTo(0, 0); } else if (bt.dataset.das === 'kalkulator') { berhenti(); tampilHalaman('kalkulator'); window.scrollTo(0, 0); isiKalkulator(); } else pilihDas(bt.dataset.das); };
  });
  function sorotDas() {
    for (const k in lapisDas) { const ini = k === dasAktif; lapisDas[k].forEach((l) => l.setStyle({ color: ini ? '#f2b705' : '#ffffff', weight: ini ? 3.5 : 1.2, opacity: ini ? 1 : 0.7, dashArray: ini ? null : '4 4', fill: ini, fillColor: '#013880', fillOpacity: ini ? 0.08 : 0 })); }
    for (const b of BANGUNAN) { const g = lapisPeta[b.id]; if (!g) continue; const ini = b.das === dasAktif; g.eachLayer((l) => l.eachLayer && l.eachLayer((m) => m.setStyle && m.setStyle({ opacity: ini ? 1 : 0.35, fillOpacity: ini ? (m.feature && m.feature.geometry.type === 'Point' ? 1 : 0.25) : 0.12 }))); }
  }
  function q25Akhir(d) { // Q25 eksisting di titik kartu DAS dari Excel desain akhir 06: 6B (L0), 6C (B0), 6E (Boting)
    const S6 = '06_REDUKSI_BANGUNAN', g = window.WB[S6] || []; const teks = (r) => String((g[r] || [])[0] || '').trim();
    if (d === 'Boting') { const i0 = g.findIndex((x, r) => /^LANGKAH 6E/.test(teks(r))); if (i0 < 0) return NaN; for (let r = i0; r < i0 + 12; r++) if (teks(r) === 'Q25') return num(book.get(S6, r, 1)); return NaN; }
    const i0 = g.findIndex((x, r) => teks(r) === d + ' Q25'); if (i0 < 0) return NaN;
    for (let r = i0 + 1; r < i0 + 6; r++) if (/^[LB]0 Eksisting/i.test(teks(r))) return num(book.get(S6, r, 1)); return NaN;
  }
  function isiKartuDas() {
    const Q = { Latuppa: [barisKode('K1'), 'Outlet Kolam 1'], Battang: [barisKode('KB'), 'Outlet Kolam Battang'], Boting: [barisKode('BT'), 'Muara Boting'] };
    $('kartuDas').innerHTML = ['Latuppa', 'Battang', 'Boting'].map((d) => {
      const bs = BANGUNAN.filter((b) => b.das === d && !b.sembunyi); const jenis = {}; bs.forEach((b) => { const n = T(JENIS[tipe(b)].judul); jenis[n] = (jenis[n] || 0) + 1; });
      let q25 = q25Akhir(d); if (!isFinite(q25)) q25 = num(book.get('01_DATA', Q[d][0] - 1, 14)); // Excel desain akhir 06 (eksisting dengan aliran dasar), cadangan 01_DATA
      return '<button class="das-kartu" data-das="' + d + '"><span class="label">' + T('DAS') + '</span><b>' + d + '</b>' +
        '<span class="angka-das">' + fmt(q25, 0) + ' <small>m³/s</small></span><span class="kecil">' + TF('Q25 di {0}', T(Q[d][1])) + '</span>' +
        '<ul>' + Object.entries(jenis).map(([n, c]) => '<li>' + esc(n) + '</li>').join('') + '</ul><span class="buka">' + T('Buka DAS') + ' →</span></button>';
    }).join('');
    $('kartuDas').querySelectorAll('.das-kartu').forEach((el) => el.onclick = () => pilihDas(el.dataset.das));
  }
  function isiDaftar() {
    const ul = $('daftar'); ul.innerHTML = '';
    for (const b of BANGUNAN.filter((x) => x.das === dasAktif && !x.sembunyi)) {
      const li = document.createElement('li'); li.dataset.id = b.id;
      li.innerHTML = '<span>' + T(b.nama) + '</span><span class="lencana"></span>';
      li.onclick = () => { berhenti(); sibuk('Membuka bangunan dan menghitung ulang…', () => bukaBangunan(b)); };
      ul.appendChild(li);
    }
    daftarStatus();
  }
  const WARNA_PETA = { bendung: '#7b1fa2', sabo: '#6d4c41', checkdam: '#2e7d32', bendungan: '#c62828', kolam: '#0372c2', floodway: '#e65100', tanggul: '#455a64', mangrove: '#1b5e20' };
  let peta, lapisPeta = {}, lapisBentuk = {}, bentukAktif = null;
  // legenda peta; sabuk mangrove bisa dimatikan untuk melihat pantai eksisting (ikut pilihan animasi muara)
  function isiLegendaPeta() {
    const nyala = !lapisPeta.mangrove || (peta && peta.hasLayer(lapisPeta.mangrove));
    $('legendaPeta').innerHTML = Object.entries({ bendung: 'Bendung', sabo: 'Sabo dam', checkdam: 'Checkdam', bendungan: 'Bendungan', kolam: 'Kolam retensi', floodway: 'Floodway', tanggul: 'Tanggul', mangrove: 'Dinding mangrove' }).map(([k, v]) => '<span style="--w:' + WARNA_PETA[k] + '">' + T(v) + '</span>').join('') +
      '<span class="lg-titik" style="--w:#ffffff">' + T('Titik kontrol debit') + '</span>' + '<label class="lg-mangrove"><input type="checkbox" id="petaMangrove"' + (nyala ? ' checked' : '') + '><span style="--w:#43a047">' + T('Sabuk mangrove rencana') + '</span></label>';
    $('petaMangrove').onchange = () => { const v = $('petaMangrove').checked; aturMangrovePeta(v); if (!v && sv.mode !== 'eksisting') { sv.mode = 'eksisting'; if ($('svMode')) isiSvMuara(); } else if (v && sv.mode === 'eksisting') { sv.mode = 'banding'; if ($('svMode')) isiSvMuara(); } };
  }
  function isiPeta() {
    peta = L.map('peta', { zoomControl: true });
    const citra = L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19, attribution: 'Citra © Esri' });
    // peta jalan dari server Esri yang sama dengan citra (tile.openstreetmap.org menolak halaman yang dibuka dari berkas lokal)
    const osm = L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/World_Street_Map/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19, attribution: 'Peta © Esri, HERE, OpenStreetMap' });
    const label = L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Boundaries_and_Places/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19 });
    citra.addTo(peta); L.control.layers({ 'Citra satelit': citra, 'Peta jalan': osm }, { 'Nama tempat': label }).addTo(peta);
    const F = window.PETA.features;
    const das = F.filter((f) => /^DAS/.test(f.properties.name));
    for (const f of das) { const nm = f.properties.name; const k = /Latuppa/.test(nm) ? 'Latuppa' : /Battang/.test(nm) ? 'Battang' : 'Boting'; if (/kaki bukit/.test(nm)) continue; const ly = L.geoJSON(f, { style: { color: '#ffffff', weight: 1.2, fill: false } }).bindTooltip(T('DAS') + ' ' + k).addTo(peta); (lapisDas[k] = lapisDas[k] || []).push(ly); }
    // fitur bangunan Latuppa
    let batas = [];
    for (const b of BANGUNAN) {
      if (b.sembunyi) continue; // bagian bangunan lain (Kolam Bd ikut Bendung Bd)
      const cocok = F.filter((f) => (b.peta instanceof RegExp ? b.peta.test(f.properties.name) : f.properties.name.startsWith(b.peta)) || (b.genangan && f.properties.name === b.genangan));
      const grup = L.featureGroup(), bentuk = L.featureGroup(); // grup: titik bangunan (selalu tampil); bentuk: garis dan bidang, tampil hanya saat bangunan dipilih
      const buka = () => { berhenti(); sibuk('Membuka bangunan dan menghitung ulang…', () => bukaBangunan(b)); };
      for (const f of cocok) {
        const w = WARNA_PETA[b.jenis];
        const lyr = L.geoJSON(f, {
          pointToLayer: (ft, ll) => L.circleMarker(ll, { radius: b.jenis === 'checkdam' ? 5 : 8, color: '#fff', weight: 2, fillColor: w, fillOpacity: 1 }),
          style: /^Dinding mangrove/.test(f.properties.name) ? { color: '#0b3d14', weight: 1.5, fillColor: '#1b5e20', fillOpacity: 0.75 } : /^Saluran keluar muara/.test(f.properties.name) ? { color: '#4fc3f7', weight: 3, dashArray: '6 4' } : /genangan muka air PMF/.test(f.properties.name) ? { color: '#7b1fa2', weight: 1.2, dashArray: '5 4', fillColor: '#ce93d8', fillOpacity: 0.22 } : /genangan MAN/.test(f.properties.name) ? { color: '#0372c2', weight: 1.5, fillColor: '#4fc3f7', fillOpacity: 0.4 } : /kaki tubuh/.test(f.properties.name) ? { color: '#455a64', weight: 1.5, fillColor: '#90a4ae', fillOpacity: 0.6 } : /as puncak/.test(f.properties.name) ? { color: '#111111', weight: 3.5 } : /muka air/i.test(f.properties.name) ? { color: '#0372c2', weight: 1.5, fillColor: '#4fc3f7', fillOpacity: 0.3 } : /^Kolam Bd: batas/.test(f.properties.name) ? { color: w, weight: 2, dashArray: '6 4', fill: false } : /tanggul/i.test(f.properties.name) && b.jenis !== 'tanggul' ? { color: '#6d4c41', weight: 4 } : { color: w, weight: f.geometry.type === 'LineString' ? 3.5 : 2, fillColor: w, fillOpacity: 0.25 }
        });
        lyr.bindTooltip(f.properties.name.replace(/\s*\(Q25.*$/, ''), { className: 'label-bangunan' });
        lyr.on('click', buka);
        (f.geometry.type === 'Point' ? grup : bentuk).addLayer(lyr);
      }
      if (!grup.getLayers().length && bentuk.getLayers().length) { // tanpa titik: satu titik wakil di tengah garis atau bidang
        const f0 = cocok.find((f) => f.geometry.type !== 'Point'); let ll;
        if (f0 && f0.geometry.type === 'LineString') { const k = f0.geometry.coordinates; const p = k[Math.floor(k.length / 2)]; ll = L.latLng(p[1], p[0]); } else ll = bentuk.getBounds().getCenter();
        grup.addLayer(L.circleMarker(ll, { radius: 8, color: '#fff', weight: 2, fillColor: WARNA_PETA[b.jenis], fillOpacity: 1 }).bindTooltip(T(b.nama), { className: 'label-bangunan' }).on('click', buka));
      }
      grup.addTo(peta); lapisPeta[b.id] = grup; lapisBentuk[b.id] = bentuk;
      if (cocok.length) { const bb = L.latLngBounds(grup.getBounds().getSouthWest(), grup.getBounds().getNorthEast()); if (bentuk.getLayers().length) bb.extend(bentuk.getBounds()); batas.push(bb); batasDas[b.das] = batasDas[b.das] ? batasDas[b.das].extend(bb) : L.latLngBounds(bb.getSouthWest(), bb.getNorthEast()); }
    }
    // sungai lain (abu abu), untuk konteks
    for (const f of F) {
      const n = f.properties.name;
      if (/^(Latuppa hilir|Mawa Songka|Ratona|Battang hilir|Botung kaki|Salu Bot)/.test(n)) L.geoJSON(f, { style: { color: '#4fc3f7', weight: 3 } }).bindTooltip(n.replace(/\s*\(Q25.*$/, '')).addTo(peta);
    }
    // titik kontrol debit hilir (KMZ desain akhir), acuan tabel reduksi bertahap
    const titikKontrol = L.layerGroup(F.filter((x) => x.properties.folder === 'Titik kontrol').map((f) => { const [x, y] = f.geometry.coordinates; return L.circleMarker([y, x], { radius: 6, color: '#263238', weight: 2.5, fillColor: '#ffffff', fillOpacity: 1 }).bindTooltip(T(f.properties.name)); }));
    // sabuk mangrove pantai Battang sampai Latuppa (KMZ peta_mangrove_floodway, luas dari Excel 24) dan celah muara bebas mangrove
    const mg = F.filter((f) => /^Sabuk mangrove/.test(f.properties.name)), cel = F.filter((f) => /^Celah muara/.test(f.properties.name));
    if (mg.length) { const bTL = BANGUNAN.find((x) => x.id === 'TL'); const grup = L.featureGroup();
      for (const f of mg) grup.addLayer(L.geoJSON(f, { style: { color: '#1b5e20', weight: 1, fillColor: '#43a047', fillOpacity: 0.45 } }));
      for (const f of cel) grup.addLayer(L.geoJSON(f, { style: { color: '#4fc3f7', weight: 1.2, dashArray: '4 3', fillColor: '#b3e5fc', fillOpacity: 0.25 } }).bindTooltip(T('Celah muara bebas mangrove')));
      grup.eachLayer((ly) => { if (!ly.getTooltip()) ly.bindTooltip(T('Sabuk mangrove pantai Battang sampai Latuppa (klik untuk analisis)'), { className: 'label-bangunan' }); });
      // klik sabuk: buka dinding mangrove muara terdekat (Latuppa, Battang atau Boting)
      grup.on('click', (e) => { let pilih = null, dmin = Infinity; for (const x of BANGUNAN.filter((y) => y.jenis === 'mangrove')) { const L0 = lapisBentuk[x.id] && lapisBentuk[x.id].getLayers().length ? lapisBentuk[x.id] : lapisPeta[x.id]; if (!L0 || !L0.getLayers().length) continue; const d = e.latlng.distanceTo(L0.getBounds().getCenter()); if (d < dmin) { dmin = d; pilih = x; } }
        if (!pilih) pilih = bTL; if (!pilih) return; berhenti(); sibuk('Membuka bangunan dan menghitung ulang…', () => { if (pilih.das !== dasAktif) { dasAktif = pilih.das; $('namaDas').textContent = pilih.das; isiDaftar(); tampilBeranda(false); } bukaBangunan(pilih); }); });
      grup.addTo(peta); lapisPeta.mangrove = grup; }
    peta.fitBounds((batasDas[dasAktif] || batas.reduce((a, b) => a.extend(b))).pad(0.08)); sorotDas(); titikKontrol.addTo(peta);
    isiLegendaPeta();
  }
  let sorotan = null;
  function sorotPeta(b) { // bangunan terpilih: garis dan bidangnya baru tampil, lingkaran kuning berdenyut di titiknya, nama tampil, peta mengarah ke sana
    if (!peta) return; if (sorotan) { peta.removeLayer(sorotan); sorotan = null; } if (bentukAktif) { peta.removeLayer(bentukAktif); bentukAktif = null; }
    sorotDas(); // gaya bangunan kembali normal
    const g = lapisPeta[b.induk || b.id], bt = lapisBentuk[b.induk || b.id]; if (!g || !g.getLayers().length) return;
    const tiap = (grp, f) => grp.eachLayer((l) => (l.eachLayer ? l.eachLayer(f) : f(l)));
    sorotan = L.featureGroup();
    if (bt && bt.getLayers().length) { bentukAktif = bt.addTo(peta);
      tiap(bt, (m) => { const ft = m.feature; if (ft && m.getLatLngs) L.geoJSON(ft, { interactive: false, style: { color: '#ffeb3b', weight: /LineString/.test(ft.geometry.type) ? 10 : 6, opacity: 0.85, fill: false, lineCap: 'round', className: 'sorot-garis' } }).addTo(sorotan); }); }
    tiap(g, (m) => { if (m.getLatLng) { L.circleMarker(m.getLatLng(), { interactive: false, radius: 15, color: '#ffeb3b', weight: 4, fill: false, className: 'sorot-denyut' }).addTo(sorotan); if (m.setStyle) m.setStyle({ opacity: 1, fillOpacity: 1 }); } });
    const bb = L.latLngBounds(g.getBounds().getSouthWest(), g.getBounds().getNorthEast()); if (bt && bt.getLayers().length) bb.extend(bt.getBounds()); const c = g.getLayers().length === 1 && g.getLayers()[0].getLatLng ? g.getLayers()[0].getLatLng() : bb.getCenter();
    L.marker(c, { interactive: false, keyboard: false, zIndexOffset: 1000, icon: L.divIcon({ className: 'label-sorot', html: '<span>' + esc(T(b.nama)) + '</span>', iconSize: null }) }).addTo(sorotan);
    sorotan.addTo(peta); if (bentukAktif) bentukAktif.bringToFront(); g.bringToFront();
    try { peta.invalidateSize(); if (peta.getSize().x > 0) { const tuju = bb.pad(0.6); if (!peta.getBounds().contains(tuju) || peta.getZoom() < 13) peta.flyToBounds(tuju, { maxZoom: 15, duration: 0.8 }); } } catch (e) { /* peta belum tampil */ }
  }


  // ---------- animasi ----------
  let lalu = 0, atasTerlihat = true;
  if ('IntersectionObserver' in window) { const lihat = new Map(); const io = new IntersectionObserver((es) => { for (const e of es) lihat.set(e.target, e.isIntersecting); atasTerlihat = [...lihat.values()].some(Boolean); }); io.observe(kan); io.observe(graf); }
  function loop(ts) {
    const dt = lalu ? Math.min(60, ts - lalu) : 16; lalu = ts; perf = ts; jamVis += dt * st.laju;
    if (st.tTuju !== null && st.tTuju !== undefined) { // geser waktu: bergerak mulus ke waktu tujuan (seperti rewind)
      const sisa = st.tTuju - st.t; st.arah = sisa < 0 ? -1 : 1;
      const langkah = Math.max(0.04 * dt, Math.abs(sisa) * Math.min(1, dt / 220));
      if (Math.abs(sisa) <= langkah) { st.t = st.tTuju; st.tTuju = null; if (!st.main) st.arah = 1; } else st.t += Math.sign(sisa) * langkah;
    } else if (st.main) {
      st.t += st.arah * dt / 1000 * 6 * st.laju;
      if (st.t > 144) st.t = 0; if (st.t < 0) { st.t = 0; berhenti(); }
    }
    if (atasTerlihat || !('IntersectionObserver' in window)) gambar(dt * Math.min(4, st.laju)); cfdLangkah(dt); // gambar atas tidak digambar ulang saat di luar layar (CFD lebih cepat)
    requestAnimationFrame(loop);
  }
  function labelPutar() { $('btnPutar').textContent = st.main && st.arah > 0 ? T('❚❚ Jeda') : T('▶ Putar banjir'); $('btnMundur').textContent = st.main && st.arah < 0 ? T('❚❚ Jeda') : T('◀◀ Mundur'); }
  function berhenti() { st.main = false; st.arah = 1; st.tTuju = null; labelPutar(); }
  $('btnPutar').onclick = () => { if (st.main && st.arah > 0) st.main = false; else { st.main = true; st.arah = 1; if (st.t >= 143) st.t = 0; } st.tTuju = null; labelPutar(); };
  $('btnMundur').onclick = () => { if (st.main && st.arah < 0) { st.main = false; st.arah = 1; } else { st.main = true; st.arah = -1; if (st.t <= 1) st.t = 144; } st.tTuju = null; labelPutar(); };
  $('cekUkuran').onchange = () => gambar(0); $('cekMukaAir').onchange = () => gambar(0);
  function isiFwUkur() { // penggeser titik ukur timbunan floodway (hanya bila panel Excel punya ukuran timbunan)
    const u = (st.geo && st.geo.ukr || []).find((q) => q.arah === 'v' && /^timbunan di atas puncak pipa/.test(q.lab)); $('fwUkurLabel').hidden = !u || st.b.jenis !== 'floodway'; if ($('fwUkurLabel').hidden) return;
    const a = st.geo.L.a, e = $('fwUkur'), x = isFinite(st.fwUkurX) ? st.fwUkurX : u.x1; e.min = Math.ceil(a[0][0]); e.max = Math.floor(isFinite(st.ser.L) ? Math.min(st.ser.L, a[a.length - 1][0]) : a[a.length - 1][0]); e.value = x; $('fwUkurNilai').textContent = fmt(x, 0) + ' m';
  }
  $('fwUkur').oninput = (e) => { st.fwUkurX = +e.target.value; $('fwUkurNilai').textContent = fmt(st.fwUkurX, 0) + ' m'; if (!$('cekUkuran').checked) $('cekUkuran').checked = true; gambar(0); };
  $('kecepatan').onchange = (e) => { st.laju = +e.target.value; };
  let geserGrafik = false;
  const tujuWaktu = (e) => { const r = graf.getBoundingClientRect(); const cx = (e.touches ? e.touches[0].clientX : e.clientX); const f = (cx - r.left - 46) / (r.width - 58); st.tTuju = Math.max(0, Math.min(144, f * 144)); };
  graf.addEventListener('mousedown', (e) => { geserGrafik = true; tujuWaktu(e); });
  window.addEventListener('mousemove', (e) => { if (geserGrafik) tujuWaktu(e); });
  window.addEventListener('mouseup', () => { geserGrafik = false; });
  graf.addEventListener('touchstart', (e) => { tujuWaktu(e); e.preventDefault(); }, { passive: false });
  graf.addEventListener('touchmove', (e) => { tujuWaktu(e); e.preventDefault(); }, { passive: false });
  $('reset').onclick = () => { const b = st.b; st.u17 = {}; if (st.jar) delete st.jar[b.id]; if (st.bish) delete st.bish[b.id]; if (st.fem) delete st.fem[b.id]; st.selisih[b.id] = {}; st.tepi[b.id] = 0; delete st.kala[b.id]; delete st.kondisi[b.id]; berhenti(); sibuk('Mengembalikan ke desain resmi…', () => { bukaBangunan(b); daftarStatus(); }); };
  window.addEventListener('resize', () => { aturUkuran(); aturUkuranCfd(); hitungView(); gambar(0); gambarCfd(); femGambar(); ['grafikRedA', 'grafikRedB'].forEach((k) => gambarRed($(k))); });

  // ---------- bahasa: terjemahkan teks tetap di halaman ----------
  const asliTeks = new Map();
  function rekamTeks() {
    const w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT); let n;
    while ((n = w.nextNode())) { const t = n.nodeValue.trim(); if (t && /[a-z]/i.test(t) && !n.parentElement.closest('script,style,#peta')) asliTeks.set(n, n.nodeValue); }
    document.querySelectorAll('[title],[alt]').forEach((el) => { if (el.title) el.dataset.tAsli = el.title; if (el.alt) el.dataset.altAsli = el.alt; });
  }
  function terjemahTetap() {
    for (const [n, asli] of asliTeks) { if (!n.isConnected) { asliTeks.delete(n); continue; } const t = asli.trim(); const tr = T(t); n.nodeValue = asli.replace(t, tr); }
    document.querySelectorAll('[data-t-asli]').forEach((el) => { el.title = T(el.dataset.tAsli); });
    document.querySelectorAll('[data-alt-asli]').forEach((el) => { el.alt = T(el.dataset.altAsli); });
    document.documentElement.lang = LANG; document.title = T('Desain Bangunan Pengendali Banjir Latuppa, Battang, Boting');
    document.querySelectorAll('#pilihBahasa button').forEach((b) => b.classList.toggle('aktif', b.dataset.lang === LANG));
  }
  document.querySelectorAll('#pilihBahasa button').forEach((bt) => bt.onclick = () => {
    LANG = bt.dataset.lang; try { localStorage.setItem('bahasa', LANG); } catch (e) { /* abaikan */ }
    sibuk(LANG === 'en' ? 'Switching language…' : 'Mengganti bahasa…', () => { terjemahTetap(); isiDaftar(); isiKartuDas(); if (st.b && !$('tata').hidden) bukaBangunan(st.b); if (!$('kalkulator').hidden) isiKalkulator(); }); labelPutar(); $('cfdPutar').textContent = T(cf.jalan ? '❚❚ Jeda CFD' : '▶ Jalankan CFD');
    isiLegendaPeta();
  });
  // tanda sibuk: tampil dulu, baru menghitung (agar layar sempat digambar)
  let sibukN = 0;
  // ---------- Kalkulator banjir hilir (Excel desain akhir 10_KALKULATOR: 10A kapasitas dan kala rencana, 10B kriteria,
  // 10C daftar bangunan, 10D pilihan bawaan, 10E debit semua kombinasi + status TERATASI dari rumus Excel) ----------
  const SK = '10_KALKULATOR';
  const kalk = { das: 'Latuppa', pilih: null, lain: {}, tgl: {}, target: {}, pesan: {}, ubah: false };
  // ---------- pengaturan pengguna: disimpan di peramban (localStorage), dipakai lagi saat web dibuka; Desain awal mengembalikan semuanya ke Excel ----------
  const KUNCI_SIMPAN = 'fsbanjir_pengaturan_v1';
  function dataPengaturan() {
    const isi = (o) => { const r = {}; for (const k in o || {}) { const v = o[k]; if (v === undefined || v === null || v === '' || (typeof v === 'object' && !Object.keys(v).length)) continue; r[k] = v; } return r; };
    const sel = {}; for (const id in st.selisih) { const s = st.selisih[id] || {}, o = {}; for (const r in s) if (s[r] !== undefined && s[r] !== indeksNol(+r)) o[r] = s[r]; if (Object.keys(o).length) sel[id] = o; }
    const tepi = {}; for (const id in st.tepi) if (st.tepi[id]) tepi[id] = st.tepi[id];
    const d = { selisih: sel, tepi, u17: isi(st.u17), kondisi: isi(st.kondisi), jar: isi(st.jar), bish: isi(st.bish), fem: isi(st.fem) };
    if (kalk.ubah && kalk.pilih) d.kalk = { pilih: kalk.pilih, tgl: kalk.tgl, lain: isi(kalk.lain), target: kalk.target };
    return d;
  }
  const kosongPengaturan = (d) => !d.kalk && ['selisih', 'tepi', 'u17', 'kondisi', 'jar', 'bish', 'fem'].every((k) => !Object.keys(d[k]).length);
  function bacaSimpan() { try { return localStorage.getItem(KUNCI_SIMPAN); } catch (e) { return null; } }
  function tandaSimpan() {
    const el = $('simpanStatus'); if (!el) return; const d = dataPengaturan(), cur = JSON.stringify(d), sv = bacaSimpan(), kos = kosongPengaturan(d);
    const [t, k] = sv && sv === cur ? (kos ? ['desain awal', 'awal'] : ['pengaturan tersimpan', 'simpan']) : kos ? ['desain awal', 'awal'] : ['perubahan belum disimpan', 'belum'];
    if (el.dataset.k !== k || el.dataset.l !== LANG) { el.textContent = T(t); el.dataset.k = k; el.dataset.l = LANG; el.className = 'simpan-status ' + k; }
  }
  (function muatPengaturan() {
    let d = null; try { d = JSON.parse(bacaSimpan() || 'null'); } catch (e) { d = null; } if (!d || typeof d !== 'object') return;
    Object.assign(st.selisih, d.selisih || {}); Object.assign(st.tepi, d.tepi || {}); Object.assign(st.u17, d.u17 || {}); Object.assign(st.kondisi, d.kondisi || {});
    st.jar = Object.assign(st.jar || {}, d.jar || {}); st.bish = Object.assign(st.bish || {}, d.bish || {}); st.fem = Object.assign(st.fem || {}, d.fem || {});
    if (d.kalk && d.kalk.pilih) { kalk.pilih = d.kalk.pilih; kalk.tgl = d.kalk.tgl || {}; kalk.lain = d.kalk.lain || {}; kalk.target = d.kalk.target || {}; kalk.ubah = true; }
  })();
  function segarHalaman() { if (!$('kalkulator').hidden) isiKalkulator(); else if (!$('tata').hidden && st.b) { bukaBangunan(st.b); daftarStatus(); } }
  $('btnSimpan').onclick = () => { try { localStorage.setItem(KUNCI_SIMPAN, JSON.stringify(dataPengaturan())); } catch (e) { /* peramban menolak penyimpanan */ } tandaSimpan(); };
  $('btnAwal').onclick = () => {
    try { localStorage.removeItem(KUNCI_SIMPAN); } catch (e) { /* abaikan */ }
    st.selisih = {}; st.tepi = {}; st.u17 = {}; st.kondisi = {}; st.jar = {}; st.bish = {}; st.fem = {}; st.kala = {};
    kalk.pilih = null; kalk.tgl = {}; kalk.lain = {}; kalk.target = {}; kalk.pesan = {}; kalk.ubah = false;
    berhenti(); sibuk('Mengembalikan ke desain resmi…', () => { segarHalaman(); tandaSimpan(); });
  };
  setInterval(tandaSimpan, 1000); tandaSimpan();
  const KALK_WEB = { FW2: 'FW' }; // kode Excel yang halamannya memakai id lain di web
  // ukuran alur kota di kalkulator = geser ukuran halaman Tanggul dan normalisasi (DASHBOARD baris 188 sampai 190, disimpan di st.selisih[TL|TB|TT]);
  // nilainya ditulis ke sel kuning Excel 10A (B_n, Δd, Δt) sehingga kapasitas 10A, kriteria 10B dan status 10E dihitung ulang oleh rumus Excel
  const ALUR_UKURAN = [[188, 'B_n', 'Lebar dasar normalisasi', 'm'], [189, 'Δd', 'Pendalaman', 'm'], [190, 'Δt', 'Tambahan tanggul di atas jalan', 'm']];
  const KOL_DAS = { Latuppa: 2, Battang: 3, Boting: 4 };
  function baris10A(sim) { const g = window.WB[SK] || []; for (let r = 0; r < g.length; r++) { const x = g[r] || []; if (/^LANGKAH 10B/.test(String(x[0] || ''))) break; if (x[1] === sim) return r; } return -1; }
  function kodeAlur(das) { const b = BANGUNAN.find((x) => x.das === das && x.jenis === 'tanggul'); return b ? b.id : null; }
  const angkaSel = (x) => { const v = parseFloat(String(x).replace(',', '.')); return isFinite(v) ? v : 0; }; // pilihan selisih di DASHBOARD tersimpan sebagai teks
  function indeksAlur(kode, r) { const s = (st.selisih[kode] || {})[r]; return s !== undefined && daftarSelisih(r)[s] !== undefined ? s : indeksNol(r); }
  function kalkPasangAlur() {
    book.reset();
    for (const das in KOL_DAS) {
      const kode = kodeAlur(das), c = KOL_DAS[das]; if (!kode) continue;
      for (const [r, sim] of ALUR_UKURAN) { const rr = baris10A(sim); if (rr < 0) continue; const v0 = num(book.rawAsli(SK, rr, c)), dv = angkaSel(daftarSelisih(r)[indeksAlur(kode, r)]); if (isFinite(v0) && dv) book.setA(SK, String.fromCharCode(65 + c) + (rr + 1), v0 + dv); }
    }
  }
  function nilai10A(sim, das) { const rr = baris10A(sim); return rr < 0 ? NaN : num(book.get(SK, rr, KOL_DAS[das])); }
  function lolosSampai(D, R, tg) { let s = null; for (let i = 0; i < D.kala.length; i++) { if (/^TERATASI/.test((tg ? R.stT : R.stE)[i] || '')) s = D.kala[i]; else break; } return s; }
  // ukuran secukupnya: dari semua pilihan geser ukuran (lebar dasar tidak lebih sempit dari alur eksisting) dipilih kapasitas terkecil yang masih ≥ Q puncak target
  function kalkSecukupnya(D, das, t) {
    const kode = kodeAlur(das), c = KOL_DAS[das], i = D.kala.indexOf(t), R = D.komb[kalkKunci(D).kunci]; if (!kode || i < 0 || !R) return null;
    const Qt = R.Q[i], rQw = baris10A('Q_w'), B0 = nilai10A('B', das), Qe = nilai10A('Q_e', das);
    const op = ALUR_UKURAN.map(([r]) => daftarSelisih(r).map(angkaSel)), rr = ALUR_UKURAN.map(([, sim]) => baris10A(sim)), v0 = rr.map((x) => num(book.rawAsli(SK, x, c)));
    const sel = (k, v) => book.setA(SK, String.fromCharCode(65 + c) + (rr[k] + 1), v);
    let best = null;
    op[0].forEach((a, ia) => { const Bn = v0[0] + a; if (!(Bn >= B0 - 1e-9)) return; op[1].forEach((b, ib) => { const dd = v0[1] + b; if (dd < -1e-9) return; op[2].forEach((d, id) => { const dt = v0[2] + d; if (dt < -1e-9) return;
      sel(0, Bn); sel(1, dd); sel(2, dt); const Qw = num(book.get(SK, rQw, c)); if (!(Qw >= Qt - 1e-9)) return;
      const lebih = (x) => Qw < x.Qw - 1e-6 || (Math.abs(Qw - x.Qw) <= 1e-6 && (Bn < x.Bn || (Bn === x.Bn && dd < x.dd)));
      if (!best || lebih(best)) best = { ia, ib, id, Qw, Bn, dd, dt }; }); }); });
    kalkPasangAlur();
    return { kode, t, Qt, Qe, eks: Qe >= Qt - 1e-9, best };
  }
  function kalkData() {
    const g = window.WB[SK]; if (!g) return null;
    const tx = (r, c) => { if (c < 0) return ''; const v = book.get(SK, r, c); return v == null ? '' : String(v); };
    const cari = (b) => g.findIndex((x) => x && x[0] === 'DAS' && x[1] === b);
    const iB = cari('Kode'), iK = cari('Kombinasi'), iC = cari('Kondisi alur'); if (iB < 0 || iK < 0 || iC < 0) return null;
    const kepB = g[iB].map((v) => String(v == null ? '' : v)), cB = (t) => kepB.indexOf(t);
    const bang = []; for (let r = iB + 1; r < g.length && g[r] && g[r][0]; r++) bang.push({ das: tx(r, 0), kode: tx(r, cB('Kode')), nama: tx(r, cB('Bangunan')), grup: tx(r, cB('Grup')), red: /^ya/i.test(tx(r, cB('Mereduksi'))), guna: tx(r, cB('Kegunaan')) });
    const kepC = g[iC].map((v) => String(v == null ? '' : v)), cC = (t) => kepC.indexOf(t);
    const krit = {}; for (let r = iC + 1; r < g.length && g[r] && g[r][0]; r++) { const d = tx(r, 0), o = { kondisi: tx(r, cC('Kondisi alur')), kode: tx(r, cC('Kode alur')), Qk: num(book.get(SK, r, cC('Kapasitas alur hilir'))), w: num(book.get(SK, r, cC('Jagaan'))), syarat: tx(r, cC('Syarat teratasi')), sumber: tx(r, cC('Sumber kriteria')) }; krit[d] = krit[d] || {}; krit[d][o.kode ? 'tgl' : 'eks'] = o; }
    const kepK = g[iK].map((v) => String(v == null ? '' : v)), kala = kepK.map((t, i) => [t, i]).filter(([t]) => /^Q\d+$/.test(t));
    const komb = {}; for (let r = iK + 1; r < g.length && g[r] && g[r][0]; r++) komb[tx(r, 0) + '|' + tx(r, 1)] = { Q: kala.map(([, i]) => num(book.get(SK, r, i))), stE: kala.map(([t]) => tx(r, kepK.indexOf('Status ' + t + ' alur eksisting'))), stT: kala.map(([t]) => tx(r, kepK.indexOf('Status ' + t + ' tanggul dan normalisasi'))) };
    const iR = g.findIndex((x) => x && x[0] === 'Kala ulang rencana alur kota'); const rencana = iR >= 0 ? tx(iR, 2) : 'Q25', periksa = iR >= 0 ? (/Q\d+/.exec(tx(iR, 4)) || [''])[0] : '', sumberKala = iR >= 0 ? tx(iR, 5) : '';
    const i10A = g.findIndex((x) => x && /^LANGKAH 10A/.test(String(x[0] || ''))), syaratTeks = i10A >= 0 ? tx(i10A + 1, 0) : '';
    const i10E = g.findIndex((x) => x && /^LANGKAH 10E/.test(String(x[0] || ''))), ket10E = i10E >= 0 ? tx(i10E + 1, 0) : '';
    const mt = /Latuppa ([^,]+), Battang ([^,]+), Boting ([^.]+)\./.exec(ket10E); const titik = mt ? { Latuppa: mt[1], Battang: mt[2], Boting: mt[3] } : {};
    // pilihan bawaan dari 10D (Masukan | Kode | Nilai)
    const bawaan = {}, iM = g.findIndex((x) => x && x[0] === 'Masukan' && x[1] === 'Kode');
    if (iM >= 0) for (let r = iM + 1; r < g.length && g[r] && g[r][0]; r++) { const kd = tx(r, 1), v = tx(r, 2); if (!kd) continue; const ks = kd.split('/'); if (ks.length > 1 && ks.includes(v)) bawaan[ks.join('/')] = v; else ks.forEach((k) => (bawaan[k] = v === '1' || v === '1.0' || ks.includes(v))); }
    return { bang, krit, kala: kala.map(([t]) => t), komb, rencana, periksa, sumberKala, syaratTeks, titik, apa: String((g[1] || [])[0] || ''), bawaan };
  }
  function kalkAwal(D) {
    if (kalk.pilih) return; kalk.pilih = {};
    for (const x of D.bang) {
      if (!x.red) { const k = D.krit[x.das] && D.krit[x.das].tgl; if (k && k.kode === x.kode) kalk.tgl[x.das] = D.bawaan[x.kode] !== false && D.bawaan[x.kode] !== undefined ? !!D.bawaan[x.kode] : true; continue; }
      const anggota = D.bang.filter((y) => y.das === x.das && y.grup === x.grup && y.red), kunci = x.das + '|' + x.grup;
      if (anggota.length > 1) { const kg = anggota.map((y) => y.kode).join('/'); const v = D.bawaan[kg]; if (!(kunci in kalk.pilih)) kalk.pilih[kunci] = typeof v === 'string' ? v : ''; }
      else kalk.pilih[kunci] = D.bawaan[x.kode] === undefined ? false : !!D.bawaan[x.kode];
    }
  }
  function kalkKunci(D) {
    const kode = []; for (const x of D.bang) { if (x.das !== kalk.das || !x.red) continue; const v = kalk.pilih[x.das + '|' + x.grup]; if (v === true || v === x.kode) kode.push(x.kode); }
    return { kode, kunci: kalk.das + '|' + (kode.length ? kode.join('+') : 'tanpa bangunan') };
  }
  function isiKalkulator() { idAktif = null; kalkPasangAlur();
    const D = kalkData(); if (!D) { $('kalkDaftar').innerHTML = '<p class="kecil">' + esc(T('Data kalkulator belum ada di Excel.')) + '</p>'; return; }
    kalkAwal(D); $('kalkApa').innerHTML = rumus(Tk(D.apa));
    const dasL = [...new Set(D.bang.map((x) => x.das))];
    $('kalkDas').innerHTML = dasL.map((d) => '<button data-d="' + esc(d) + '" class="' + (d === kalk.das ? 'aktif' : '') + '">' + esc(T('DAS')) + ' ' + esc(d) + '</button>').join('');
    $('kalkDas').querySelectorAll('button').forEach((bt) => (bt.onclick = () => { kalk.das = bt.dataset.d; isiKalkulator(); }));
    const B = D.bang.filter((x) => x.das === kalk.das), k = D.krit[kalk.das] || {};
    const bukaL = (kode) => { const id = KALK_WEB[kode] || kode; return BANGUNAN.some((b) => b.id === id) ? ' <a href="#" class="buka" data-id="' + esc(id) + '">' + esc(T('lihat bangunan')) + ' ›</a>' : ''; };
    let h = '<div class="kalk-grup">' + esc(T('Mengurangi debit banjir')) + '</div>'; const sudah = new Set();
    for (const x of B.filter((y) => y.red)) {
      if (sudah.has(x.grup)) continue; sudah.add(x.grup); const ang = B.filter((y) => y.red && y.grup === x.grup), kunci = x.das + '|' + x.grup, v = kalk.pilih[kunci];
      if (ang.length > 1) {
        h += '<div class="kalk-item' + (v ? ' pilih' : '') + '"><span class="nama">' + esc(T(x.grup)) + '</span><span class="opsi"><label><input type="radio" name="k_' + esc(x.grup) + '" data-k="' + esc(kunci) + '" value=""' + (!v ? ' checked' : '') + '>' + esc(T('tidak dibangun')) + '</label>' +
          ang.map((y) => '<label><input type="radio" name="k_' + esc(x.grup) + '" data-k="' + esc(kunci) + '" value="' + esc(y.kode) + '"' + (v === y.kode ? ' checked' : '') + '>' + esc(T(y.nama)) + '</label>').join('') + '</span>' +
          '<span class="guna">' + esc(T((ang.find((y) => y.kode === v) || ang[0]).guna)) + (v ? bukaL(v) : '') + '</span></div>';
      } else h += '<label class="kalk-item' + (v ? ' pilih' : '') + '"><input type="checkbox" data-k="' + esc(kunci) + '"' + (v ? ' checked' : '') + '><span class="nama">' + esc(T(x.nama)) + '</span><span class="guna">' + esc(T(x.guna)) + bukaL(x.kode) + '</span></label>';
    }
    if (k.tgl) { const x = B.find((y) => y.kode === k.tgl.kode); if (x) h += '<div class="kalk-grup">' + esc(T('Alur kota (mengubah kapasitas, bukan debit)')) + '</div><label class="kalk-item' + (kalk.tgl[kalk.das] ? ' pilih' : '') + '"><input type="checkbox" data-tgl="1"' + (kalk.tgl[kalk.das] ? ' checked' : '') + '><span class="nama">' + esc(T(x.nama)) + '</span><span class="guna">' + esc(T(x.guna)) + bukaL(x.kode) + '</span></label>'; }
    if (k.tgl) h += '<div id="kalkAlur" class="kalk-alur"></div>';
    const lain = B.filter((y) => !y.red && !(k.tgl && y.kode === k.tgl.kode));
    if (lain.length) h += '<div class="kalk-grup">' + esc(T('Fungsi lain (tidak mengurangi debit banjir)')) + '</div>' + lain.map((x) => '<label class="kalk-item' + (kalk.lain[x.kode] ? ' pilih' : '') + '"><input type="checkbox" data-lain="' + esc(x.kode) + '"' + (kalk.lain[x.kode] ? ' checked' : '') + '><span class="nama">' + esc(T(x.nama)) + '</span><span class="guna">' + esc(T(x.guna)) + bukaL(x.kode) + '</span></label>').join('');
    $('kalkDaftar').innerHTML = h;
    $('kalkDaftar').querySelectorAll('input[data-k]').forEach((el) => (el.onchange = () => { kalk.pilih[el.dataset.k] = el.type === 'radio' ? el.value : el.checked; kalk.ubah = true; kalk.pesan = {}; isiKalkulator(); }));
    $('kalkDaftar').querySelectorAll('input[data-tgl]').forEach((el) => (el.onchange = () => { kalk.tgl[kalk.das] = el.checked; kalk.ubah = true; kalk.pesan = {}; isiKalkulator(); }));
    $('kalkDaftar').querySelectorAll('input[data-lain]').forEach((el) => (el.onchange = () => { kalk.lain[el.dataset.lain] = el.checked; kalk.ubah = true; isiKalkulator(); }));
    $('kalkDaftar').querySelectorAll('a.buka').forEach((a) => (a.onclick = (e) => { e.preventDefault(); const b = BANGUNAN.find((x) => x.id === a.dataset.id); if (b) bukaDariKalk(b); }));
    isiKalkAlur(D);
    kalkHasil(D);
  }
  function bukaDariKalk(b) { berhenti(); dasAktif = b.das; tampilHalaman('tata'); $('namaDas').textContent = b.das; sorotDas(); window.scrollTo(0, 0); sibuk('Membuka bangunan dan menghitung ulang…', () => { if (peta) { peta.invalidateSize(); if (batasDas[b.das]) peta.fitBounds(batasDas[b.das].pad(0.08)); } isiDaftar(); bukaBangunan(b); }); }
  function isiKalkAlur(D) {
    const das = kalk.das, kode = kodeAlur(das), box = $('kalkAlur'); if (!box) return; if (!kode) { box.innerHTML = ''; return; }
    const b = BANGUNAN.find((x) => x.id === kode), tg = !!kalk.tgl[das], t = kalk.target[das] || D.rencana;
    let h = '<div class="kalk-grup">' + esc(T('Ukuran normalisasi dan tanggul alur kota')) + '</div><p class="kecil">' + esc(TF('Ukuran ini sama dengan geser ukuran di halaman {0}: perubahan di sini juga terlihat di sana, dan sebaliknya.', T(b.nama))) + ' <a href="#" class="buka" data-id="' + esc(kode) + '">' + esc(T('lihat bangunan')) + ' ›</a></p>';
    for (const [r, sim, lab, sat] of ALUR_UKURAN) {
      const d = daftarSelisih(r); if (!d.length) continue; const i = indeksAlur(kode, r), v = nilai10A(sim, das), dv = angkaSel(d[i]);
      h += '<div class="geser"><div>' + esc(T(lab)) + ' ' + rumus(sim) + '</div><input type="range" min="0" max="' + (d.length - 1) + '" step="1" value="' + i + '" data-r="' + r + '"><div class="nilai' + (dv ? ' ubah' : '') + '">' + fmt(v) + ' ' + sat + '<span class="kecil">' + (dv ? TF('{0} dari desain', (dv > 0 ? '+' : '') + fmt(dv)) : T('desain resmi')) + '</span></div></div>';
    }
    const B0 = nilai10A('B', das), Qe = nilai10A('Q_e', das), Qw = nilai10A('Q_w', das), w = nilai10A('w', das);
    h += '<div class="kalk-kap">' + TF('Alur eksisting: lebar dasar {0} m, kapasitas {1} m³/s.', fmt(B0, 0), fmt(Qe, 1)) + '<br><b>' + TF('Normalisasi dan tanggul: kapasitas {0} m³/s', fmt(Qw, 1)) + '</b> ' + esc(TF('(sampai puncak tanggul dikurangi jagaan {0} m, rumus Manning Excel 10A)', fmt(w, 1))) + (tg ? '' : '<br><span class="kecil">' + esc(T('Centang Tanggul dan normalisasi di atas agar ukuran ini dipakai pada status.')) + '</span>') + '</div>';
    h += '<div class="kalk-grup">' + esc(T('Target lolos banjir')) + '</div><div class="pilih-kala kalk-target">' + D.kala.map((k) => '<button data-t="' + k + '" class="' + (k === t ? 'aktif' : '') + '">' + k + (k === D.rencana ? ' · ' + esc(T('rencana')) : '') + '</button>').join('') + '</div>';
    h += '<button class="tombol-cukup" id="kalkCukup">' + esc(TF('Ukuran secukupnya untuk {0}', t)) + '</button>' + (kalk.pesan[das] ? '<p class="kalk-pesan">' + kalk.pesan[das] + '</p>' : '');
    box.innerHTML = h;
    box.querySelectorAll('input[type=range]').forEach((el) => el.addEventListener('input', () => { st.selisih[kode] = st.selisih[kode] || {}; st.selisih[kode][+el.dataset.r] = +el.value; kalk.tgl[das] = true; kalk.ubah = true; kalk.pesan = {}; clearTimeout(kalk.tunda); kalk.tunda = setTimeout(isiKalkulator, 120); }));
    box.querySelectorAll('.kalk-target button').forEach((bt) => (bt.onclick = () => { kalk.target[das] = bt.dataset.t; kalk.ubah = true; kalk.pesan = {}; isiKalkulator(); }));
    box.querySelectorAll('a.buka').forEach((a) => (a.onclick = (e) => { e.preventDefault(); const bb = BANGUNAN.find((x) => x.id === a.dataset.id); if (bb) bukaDariKalk(bb); }));
    $('kalkCukup').onclick = () => {
      const H = kalkSecukupnya(D, das, t); if (!H) return; kalk.ubah = true;
      if (H.eks) { kalk.tgl[das] = false; st.selisih[kode] = {}; kalk.pesan[das] = esc(TF('Dengan bangunan pilihan, debit {0} = {1} m³/s sudah tertampung alur eksisting ({2} m³/s): normalisasi dan tanggul tidak diperlukan untuk target ini.', t, fmt(H.Qt, 1), fmt(H.Qe, 1))); }
      else if (H.best) { kalk.tgl[das] = true; st.selisih[kode] = { 188: H.best.ia, 189: H.best.ib, 190: H.best.id }; kalk.pesan[das] = esc(TF('Ukuran terkecil yang masih menampung {0} = {1} m³/s: lebar dasar {2} m, pendalaman {3} m, tambahan tanggul {4} m, kapasitas {5} m³/s.', t, fmt(H.Qt, 1), fmt(H.best.Bn), fmt(H.best.dd), fmt(H.best.dt), fmt(H.best.Qw, 1))); }
      else kalk.pesan[das] = '<span class="status-tidak">' + esc(TF('Debit {0} = {1} m³/s belum tertampung walau memakai ukuran terbesar yang tersedia. Tambah bangunan pengurang debit di daftar kiri.', t, fmt(H.Qt, 1))) + '</span>';
      isiKalkulator();
    };
  }
  function kalkHasil(D) {
    const { kode, kunci } = kalkKunci(D), R = D.komb[kunci], R0 = D.komb[kalk.das + '|tanpa bangunan'], k = D.krit[kalk.das] || {}, tg = !!(k.tgl && kalk.tgl[kalk.das]), kr = tg ? k.tgl : k.eks;
    $('kalkTitik').textContent = D.titik[kalk.das] ? '(' + T(D.titik[kalk.das]) + ')' : '';
    const namaK = (c) => T((D.bang.find((x) => x.das === kalk.das && x.kode === c) || { nama: c }).nama);
    $('kalkKombinasi').innerHTML = '<b>' + esc(T('Bangunan pengurang debit yang dipilih')) + ':</b> ' + (kode.length ? kode.map((c) => esc(namaK(c))).join(', ') : esc(T('tidak ada (kondisi eksisting)'))) + '. <b>' + esc(T('Alur kota')) + ':</b> ' + esc(T(tg ? 'dengan tanggul dan normalisasi' : 'eksisting tanpa tanggul')) + (kr ? ', ' + esc(T('kapasitas')) + ' ' + fmt(kr.Qk, 1) + ' m³/s' : '') + '.';
    if (!R || !R0 || !kr) { $('kalkTabel').innerHTML = '<p class="kecil">' + esc(T('Kombinasi ini tidak ada di tabel Excel 10E.')) + '</p>'; return; }
    let h = '<table class="kalk-t"><tr><th>' + esc(T('Kala ulang')) + '</th><th>' + esc(T('Tanpa bangunan')) + '<br>(m³/s)</th><th>' + esc(T('Dengan pilihan')) + '<br>(m³/s)</th><th>' + esc(T('Reduksi')) + '</th><th>' + esc(T('Kapasitas alur')) + '<br>(m³/s)</th><th>' + esc(T('Status')) + '</th></tr>';
    D.kala.forEach((t, i) => {
      const st0 = (tg ? R.stT : R.stE)[i], ok = /^TERATASI/.test(st0), red = R0.Q[i] > 0 ? (R0.Q[i] - R.Q[i]) / R0.Q[i] : 0;
      const peran = t === D.rencana ? ' <span class="kecil">(' + esc(T('rencana')) + ')</span>' : t === D.periksa ? ' <span class="kecil">(' + esc(T('pemeriksaan')) + ')</span>' : '';
      h += '<tr class="' + (t === D.rencana || t === D.periksa ? 'rencana' : '') + (t === (kalk.target[kalk.das] || D.rencana) ? ' target' : '') + '"><td>' + t + peran + '</td><td>' + fmt(R0.Q[i], 1) + '</td><td>' + fmt(R.Q[i], 1) + '</td><td>' + fmt(Math.max(0, red) * 100, 1) + ' %</td><td>' + fmt(kr.Qk, 1) + '</td><td><span class="' + (ok ? 'status-ok' : 'status-tidak') + '">' + esc(T(st0 || '–')) + '</span></td></tr>';
    });
    h += '</table>'; $('kalkTabel').innerHTML = h;
    { const tt = kalk.target[kalk.das] || D.rencana, it = D.kala.indexOf(tt), ls = lolosSampai(D, R, tg), okT = it >= 0 && /^TERATASI/.test((tg ? R.stT : R.stE)[it] || '');
      const diubah = kode.filter((c) => { const id = KALK_WEB[c] || c, s = st.selisih[id] || {}; return Object.keys(s).some((r) => Math.abs(angkaSel(daftarSelisih(+r)[s[r]])) > 1e-9) || Math.abs(st.tepi[id] || 0) > 1e-9; });
      $('kalkLolos').innerHTML = '<div class="kalk-lolos ' + (okT ? 'ok' : 'tidak') + '"><b>' + esc(TF('Target {0}: {1}', tt, T(okT ? 'TERATASI' : 'TIDAK TERATASI'))) + '</b>. ' + esc(ls ? TF('Dengan pilihan ini alur kota lolos sampai {0}.', ls) : T('Dengan pilihan ini alur kota belum lolos Q2.')) + '</div>' +
        (diubah.length ? '<p class="kecil">' + esc(TF('Ukuran {0} diubah di halaman bangunannya. Debit hilir di tabel ini adalah hasil penelusuran banjir Excel dengan ukuran desain; pengaruh perubahan ukuran itu terlihat pada debit keluar di halaman bangunannya.', diubah.map((c) => namaK(c)).join(', '))) + '</p>' : ''); }
    $('kalkLegenda').innerHTML = '<span><i style="background:#257de0"></i>' + esc(T('tanpa bangunan')) + '</span><span><i style="background:#f47230"></i>' + esc(T('dengan bangunan pilihan')) + '</span><span><i style="background:#3c4756;height:2px"></i>' + esc(T('kapasitas alur kota')) + '</span>';
    kalk.grafik = { D, R, R0, kr }; gambarKalk();
    const lain = D.bang.filter((x) => x.das === kalk.das && !x.red && kalk.lain[x.kode]);
    $('kalkLain').innerHTML = lain.length ? '<div class="kalk-lain"><b>' + esc(T('Bangunan dengan fungsi lain yang ikut dipilih (tidak mengubah debit di atas)')) + ':</b><ul>' + lain.map((x) => '<li><b>' + esc(T(x.nama)) + '</b>: ' + esc(T(x.guna)) + '</li>').join('') + '</ul></div>' : '';
    $('kalkKriteria').innerHTML = '<div class="kalk-kriteria"><b>' + esc(T('Syarat teratasi')) + ':</b> ' + esc(T(kr.syarat)) + (kr.w > 0 ? ' (' + esc(T('jagaan')) + ' ' + fmt(kr.w, 1) + ' m)' : '') + '. ' + rumus(Tk(D.syaratTeks)) + '<br><b>' + esc(T('Sumber kriteria')) + ':</b> ' + rumus([...new Set((kr.sumber + (D.sumberKala ? '; ' + D.sumberKala : '')).split(/;\s*/).filter(Boolean))].map((x) => T(x)).join('; ')) + '<br><span class="sumber">' + esc(T('Sumber angka: Excel desain akhir lembar 10_KALKULATOR (tabel 10B, 10C dan 10E).')) + '</span></div>';
  }
  function gambarKalk() {
    const G = kalk.grafik, cv = $('kalkGrafik'); if (!G || !cv || $('kalkulator').hidden) return;
    const W = cv.clientWidth || 600, H = cv.clientHeight || 260, pr = window.devicePixelRatio || 1, c = siapKanvas(cv, W, H, pr);
    c.font = '600 11px Segoe UI, Arial'; const { D, R, R0, kr } = G, n = D.kala.length, pl = 52, prr = Math.max(92, Math.ceil(c.measureText(T('kapasitas alur')).width) + 14), pt = 18, pb = 34, pw = W - pl - prr, ph = H - pt - pb;
    const vmax = Math.max(kr.Qk, ...R0.Q, ...R.Q) * 1.12, lk = niceStep(vmax / 5), ym = Math.ceil(vmax / lk) * lk, Y = (v) => pt + ph * (1 - v / ym);
    c.clearRect(0, 0, W, H); c.font = '11px Segoe UI, Arial'; c.textAlign = 'right'; c.fillStyle = '#5b6675'; c.strokeStyle = '#e6ebf0'; c.lineWidth = 1;
    for (let v = 0; v <= ym + 1e-9; v += lk) { c.beginPath(); c.moveTo(pl, Y(v) + 0.5); c.lineTo(W - prr, Y(v) + 0.5); c.stroke(); c.fillText(fmt(v, 0), pl - 6, Y(v) + 4); }
    c.save(); c.translate(13, pt + ph / 2); c.rotate(-Math.PI / 2); c.textAlign = 'center'; c.fillText(T('debit puncak (m³/s)'), 0, 0); c.restore();
    const lb = pw / n, bw = Math.min(34, lb * 0.26); G.kotak = [];
    const batang = (x, v, w) => { const y = Y(v), r = Math.min(4, w / 2, (Y(0) - y) / 2); c.beginPath(); c.moveTo(x, Y(0)); c.lineTo(x, y + r); c.quadraticCurveTo(x, y, x + r, y); c.lineTo(x + w - r, y); c.quadraticCurveTo(x + w, y, x + w, y + r); c.lineTo(x + w, Y(0)); c.closePath(); c.fill(); };
    D.kala.forEach((t, i) => {
      const xc = pl + lb * (i + 0.5), x0 = xc - bw - 1, x1 = xc + 1;
      c.fillStyle = '#257de0'; batang(x0, R0.Q[i], bw); c.fillStyle = '#f47230'; batang(x1, R.Q[i], bw);
      c.fillStyle = '#3c4756'; c.font = '12px Segoe UI, Arial'; c.fillText(t + (t === D.rencana ? ' (' + T('rencana') + ')' : ''), xc, H - pb + 18);
      G.kotak.push({ x0, x1: x1 + bw, i });
    });
    c.strokeStyle = '#3c4756'; c.lineWidth = 2; c.setLineDash([6, 4]); c.beginPath(); c.moveTo(pl, Y(kr.Qk)); c.lineTo(W - prr + 2, Y(kr.Qk)); c.stroke(); c.setLineDash([]);
    c.font = '600 11px Segoe UI, Arial'; c.textAlign = 'left'; c.fillStyle = '#3c4756'; const yl = Math.max(pt + 10, Math.min(Y(0) - 18, Y(kr.Qk)));
    c.fillText(T('kapasitas alur'), W - prr + 6, yl - 2); c.fillText(fmt(kr.Qk, 0) + ' m³/s', W - prr + 6, yl + 12);
    c.strokeStyle = '#9aa5b1'; c.lineWidth = 1; c.beginPath(); c.moveTo(pl, Y(0) + 0.5); c.lineTo(W - prr, Y(0) + 0.5); c.stroke();
    c.font = '600 11px Segoe UI, Arial'; c.textAlign = 'center'; c.lineJoin = 'round'; // angka di atas batang, berhalo agar tidak tertutup garis kapasitas
    G.kotak.forEach(({ x1, i }) => { const x = x1 - bw / 2, y = Y(R.Q[i]) - 5; c.strokeStyle = '#fff'; c.lineWidth = 3.5; c.strokeText(fmt(R.Q[i], 0), x, y); c.fillStyle = '#27323d'; c.fillText(fmt(R.Q[i], 0), x, y); });
  }
  { const cv = $('kalkGrafik'), tip = $('kalkTip');
    if (cv) { cv.onmousemove = (e) => { const G = kalk.grafik; if (!G || !G.kotak) return; const r = cv.getBoundingClientRect(), x = e.clientX - r.left; const k = G.kotak.find((q) => x >= q.x0 - 6 && x <= q.x1 + 6); if (!k) { tip.hidden = true; return; } const i = k.i, red = G.R0.Q[i] > 0 ? (G.R0.Q[i] - G.R.Q[i]) / G.R0.Q[i] : 0;
        tip.innerHTML = '<b>' + G.D.kala[i] + '</b><br>' + esc(T('tanpa bangunan')) + ': ' + fmt(G.R0.Q[i], 1) + ' m³/s<br>' + esc(T('dengan bangunan pilihan')) + ': ' + fmt(G.R.Q[i], 1) + ' m³/s<br>' + esc(T('Reduksi')) + ': ' + fmt(Math.max(0, red) * 100, 1) + ' %<br>' + esc(T('kapasitas alur kota')) + ': ' + fmt(G.kr.Qk, 1) + ' m³/s';
        tip.hidden = false; tip.style.left = Math.min(r.width - 190, x + 14) + 'px'; tip.style.top = (e.clientY - r.top + 10) + 'px'; };
      cv.onmouseleave = () => (tip.hidden = true); } }
  window.addEventListener('resize', () => gambarKalk());
  function sibuk(teks, fn) { // tanda menunggu untuk semua aksi yang membuat pengguna menunggu
    sibukN++; const t0 = performance.now(); $('sibukTeks').textContent = T(teks); $('sibuk').hidden = false; document.body.style.cursor = 'progress';
    requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(() => { try { fn(); } finally { const sisa = Math.max(0, 350 - (performance.now() - t0)); setTimeout(() => { if (--sibukN <= 0) { sibukN = 0; $('sibuk').hidden = true; document.body.style.cursor = ''; } }, sisa); } }, 10)));
  }
  $('cekKet').onchange = () => document.body.classList.toggle('tanpa-ket', !$('cekKet').checked);
  // galat tak terduga ditampilkan agar mudah dilaporkan
  window.addEventListener('error', (e) => { const el = $('status'); if (el) { el.className = 'status bahaya'; el.innerHTML = T('Terjadi galat di halaman, mohon kirim tangkapan layar ini') + ': <span class="kecil">' + esc(e.message) + '</span>'; el._isi = null; } });

  // ---------- mulai ----------
  setTimeout(() => {
    rekamTeks(); if (LANG !== 'id') terjemahTetap();
    $('tata').hidden = false;
    buatPola(); isiPartikel(); isiDaftar();
    try { isiPeta(); } catch (e) { console.warn('peta gagal', e); $('peta').textContent = T('Peta tidak bisa dimuat (perlu internet).'); }
    bukaBangunan(BANGUNAN[0]); isiKartuDas();
    $('muat').hidden = true; tampilBeranda(true);
    requestAnimationFrame(loop);
  }, 30);
})();

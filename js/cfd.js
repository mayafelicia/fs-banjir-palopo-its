// Port langsung model CFD Excel (lembar 20_CFD_KONTROL, 21_CFD_SAMPING, 22_CFD_ATAS, skrip b20_cfd.py).
// Fungsi arus ψ dan vortisitas ζ 2D (Thom 1933; Roache 1998), upwind, dinding Thom, sedimen adveksi difusi.
// Rumus, grid (80 × 30 samping, 64 × 32 atas) dan parameter sama dengan Excel; ψ diselesaikan SOR merah hitam.
(function (root) {
  'use strict';
  const NX = 80, NZ = 30, MX = 64, MY = 32, g = 9.81;
  const PAR0 = { OMEGA: 1.2, NUT: 0.05, DSED: 0.25, CIN: 1, CVOL: 0.002, POR: 0.4, MORF: 200, DIN: 1 };
  // endapan: hanya di genangan hulu sebelum puncak bangunan (bukan di mercu atau muka hilir),
  // mengendap bila kecepatan dekat dasar kecil, tergerus bila besar (u_kr 0,6 m/s), tebal maks setengah kedalaman air
  function endapkan(m, DT, P) {
    const NX = m.NX || 80; let iPk = 1, zMax = -1e9; for (let i = 1; i <= NX; i++) if (m.zb[i] > zMax + 1e-6) { zMax = m.zb[i]; iPk = i; }
    const zHulu = m.zb[1];
    for (let i = 1; i <= NX; i++) {
      const jb = m.jb[i]; if (jb <= 0) continue;
      if (i >= iPk - 1 || m.zb[i] > zHulu + 0.3 * Math.max(0.1, zMax - zHulu)) { m.dep[i] = 0; continue; }
      const k = m.idx(jb, i); const ub = Math.hypot(m.u[k], m.w[k]); const fak = 1 - Math.min(2, (ub / 0.6) * (ub / 0.6));
      const zs = m.zs ? m.zs[i] : (m.zb[i] + 1); const maks = 0.5 * Math.max(0, zs - m.zb[i]);
      const laju = DT * P.MORF * m.WS * P.CVOL / (1 - P.POR) * Math.max(m.C[k], fak < 0 ? 0.5 : 0);
      m.dep[i] = Math.max(0, Math.min(maks, m.dep[i] + laju * fak));
    }
  }
  function kecEndap(d) { // Rubey (1933), sama dengan sel WS
    const D = d / 1000, a = 36 * Math.pow(8.9e-7, 2) / (g * D * D * D * 1.65);
    return (Math.sqrt(2 / 3 + a) - Math.sqrt(a)) * Math.sqrt(1.65 * g * D);
  }

  // Tabel B: hidraulika 1D bangunan terpilih (salinan rumus 20_CFD_KONTROL baris 57 sampai 119)
  function tabelB(A, KT) {
    const S = {};
    S.tipe = A.tipe; S.Q = A['Q' + KT]; S.Hb = A.Hb; S.hn = A.hn; S.Bq = A.Bq; S.qs = S.Q / S.Bq;
    S.C = A.C; S.mu = A.mu; S.bt = A.bt; S.md = A.md; S.Ds = A.Ds; S.Ls = A.Ls; S.an = A.an; S.Cc = A.Cc;
    S.H1 = S.tipe === 1 ? Math.pow(S.qs / S.C, 2 / 3) : 0;
    S.bo = S.tipe === 1 ? 0 : S.tipe === 2 ? Math.min(A.hg, S.qs / (0.6 * Math.sqrt(2 * g * A.yup))) : A.bl;
    S.zu = S.tipe === 1 ? S.Hb + S.H1 : A.yup;
    S.yc = Math.pow(S.qs * S.qs / g, 1 / 3);
    S.E0 = S.zu + S.Ds;
    S.y1a = S.qs / Math.sqrt(2 * g * S.E0);
    S.y1b = S.qs / Math.sqrt(2 * g * Math.max(0.01, S.E0 - S.y1a));
    S.y1 = S.qs / Math.sqrt(2 * g * Math.max(0.01, S.E0 - S.y1b));
    S.Fr = S.qs / S.y1 / Math.sqrt(g * S.y1);
    S.y2 = S.y1 / 2 * (Math.sqrt(1 + 8 * S.Fr * S.Fr) - 1);
    S.yt = Math.max(0.3, Math.pow(0.04 * S.qs / Math.sqrt(A.S), 0.6));
    S.xu = Math.max(4, 2 * S.zu);
    S.xc2 = S.xu + S.mu * S.Hb + S.bt;
    S.xt = S.xc2 + S.md * (S.Hb + S.Ds);
    S.Lx = S.xt + S.Ls + Math.max(8, 4 * S.y2);
    S.ztop = Math.max(S.zu, S.y2 - S.Ds, S.yt) + 0.12 * (Math.max(S.zu, S.yt) + S.Ds);
    S.zbot = -S.Ds - 0.1 * (S.ztop + S.Ds);
    S.dx = S.Lx / NX; S.dz = (S.ztop - S.zbot) / NZ; S.ax = 1 / (S.dx * S.dx); S.az = 1 / (S.dz * S.dz);
    // titik muka air
    const t1 = S.tipe === 1, xj = Math.max(S.xt, S.xc2 + (t1 ? 0 : S.bo) + 1.5 * (S.hn + S.Ds));
    const px = [0, t1 ? S.xu + S.mu * S.Hb - 3 * S.H1 : S.tipe === 3 ? S.xu + S.mu * Math.min(S.zu, S.Hb) : S.xu, S.tipe === 3 ? S.xc2 + S.md * Math.max(0, S.Hb - S.hn - S.bo) : S.xc2 + (S.tipe === 2 ? S.bo : 0),
      xj, xj + 0.5, xj + 0.5 + Math.min(0.8 * S.Ls, 6 * (S.y2 - S.y1)), S.xt + S.Ls, S.Lx];
    for (let k = 1; k < 8; k++) px[k] = Math.max(px[k - 1] + 0.01, px[k]);
    let pz = [S.zu, S.zu, t1 ? S.Hb + S.yc : S.hn + S.Cc * S.bo, -S.Ds + S.y1, -S.Ds + S.y1, -S.Ds + S.y2, -S.Ds + S.y2, Math.max(S.yt, -S.Ds + S.y2 - S.an)];
    if (S.tipe === 4) pz = pz.map(() => S.zu); // mulut masuk kolam: muka air datar setinggi MA kolam
    S.PX = px; S.PZ = pz;
    // tampak atas
    const At = {};
    At.Bu = A.Br; At.ng = A.ng; At.tp = A.tp; At.Bs = S.Bq + (At.ng - 1) * At.tp; At.Bg = S.Bq / At.ng; At.Lp = A.Lp;
    At.Lt = Math.max(1, (At.Bu - At.Bs) / 2 / Math.tan(12.5 * Math.PI / 180)); At.Bd = isFinite(A.Bd) ? A.Bd : At.Bu; At.h = Math.max(0.3, S.zu);
    At.Le = Math.max(2 * At.Lt, (At.Bd - At.Bs) / 2 / Math.tan((isFinite(A.ang) ? A.ang : 12.5) * Math.PI / 180));
    At.xs = 1.2 * At.Bu; At.Lx = At.xs + At.Lp + At.Le + 1.5 * At.Bu; At.W = Math.max(At.Bu, At.Bd) * 1.08;
    At.dx = At.Lx / MX; At.dy = At.W / MY; At.ax = 1 / (At.dx * At.dx); At.ay = 1 / (At.dy * At.dy); At.qh = S.Q / At.h;
    return { S, At };
  }

  function fQ(T, DIN) { return DIN ? (T < 25 ? 0.15 + 0.85 * T / 25 : 1 + 0.06 * Math.sin(2 * Math.PI * (T - 25) / 11) + 0.03 * Math.sin(2 * Math.PI * (T - 25) / 4.3)) : 1; }
  function interpMatch(PX, PZ, x) { // INDEX/MATCH tipe 1 seperti Excel
    let k = 0; for (let i = 0; i < 8; i++) if (PX[i] <= x) k = i; else break;
    const k2 = Math.min(7, k + 1); const f = Math.min(1, (x - PX[k]) / Math.max(0.001, PX[k2] - PX[k]));
    return PZ[k] + (PZ[k2] - PZ[k]) * f;
  }

  // ---------------- model samping ----------------
  class Samping {
    constructor(A, KT, par) { this.par = Object.assign({}, PAR0, par || {}); this.WS = kecEndap(this.par.DSED); const tb = tabelB(A, KT); this.S = tb.S; this.reset(); }
    idx(j, i) { return (j - 1) * NX + (i - 1); }
    reset() {
      const n = NX * NZ; this.T = 0; this.langkah = 0;
      this.psi = new Float64Array(n); this.zeta = new Float64Array(n); this.u = new Float64Array(n); this.w = new Float64Array(n); this.C = new Float64Array(n);
      this.gk = new Int8Array(n); this.dep = new Float64Array(NX + 1);
      this.x = []; this.z = []; for (let i = 1; i <= NX; i++) this.x[i] = (i - 0.5) * this.S.dx; for (let j = 1; j <= NZ; j++) this.z[j] = this.S.ztop - (j - 0.5) * this.S.dz;
      this.geom(); // RESET = 1: ψ = ψ0, ζ = 0, C = 0
      for (let j = 1; j <= NZ; j++) for (let i = 1; i <= NX; i++) { const k = this.idx(j, i); this.psi[k] = this.gk[k] === 1 ? 0 : (this.gk[k] === 5 || this.gk[k] === 2 ? 1 : this.psi0(j, i)); }
      this.kecepatan();
    }
    geom() {
      const S = this.S, P = this.par; const f = fQ(this.T, P.DIN); this.f = f;
      // S_PXt, S_PZt
      const PXt = [], PZt = []; const geser = [0, 0, 0, 1, 1, 1, 0, 0]; const t1 = S.tipe === 1;
      const zbase = [t1 ? S.Hb : 0, t1 ? S.Hb : 0, t1 ? S.Hb : S.hn, -S.Ds, -S.Ds, -S.Ds, -S.Ds, 0];
      for (let k = 0; k < 8; k++) {
        const xx = S.PX[k] + (geser[k] ? 3 * (S.y2 - S.y1) * (f - 1) : 0); PXt[k] = k ? Math.max(PXt[k - 1] + 0.01, xx) : xx;
        PZt[k] = Math.max(zbase[k] + 0.02, zbase[k] + (S.PZ[k] - zbase[k]) * Math.pow(f, 2 / 3));
      }
      this.PXt = PXt; this.PZt = PZt;
      this.tr = []; this.zb = []; this.zs = [];
      for (let i = 1; i <= NX; i++) {
        const x = this.x[i];
        const tr = x < S.xu ? -99 : x < S.xu + S.mu * S.Hb ? (x - S.xu) / Math.max(S.mu, 1e-6) : x <= S.xc2 ? S.Hb : S.Hb - (x - S.xc2) / Math.max(S.md, 1e-6);
        const zb = x < S.xu ? 0 : x < S.xt ? Math.min(Math.max(tr, -S.Ds), S.hn) : x < S.xt + S.Ls ? -S.Ds : x < S.xt + S.Ls + 2 * S.dx ? -S.Ds + S.an : 0;
        let zs = interpMatch(PXt, PZt, x);
        if (P.DIN && S.tipe !== 4) { // tipe 4 (mulut masuk kolam) tanpa loncatan: tidak ada gelombang loncatan
          if (x >= PXt[3] && x <= PXt[6]) zs += 0.12 * Math.max(0.2, S.y2 - S.y1) * Math.sin(x * 2.3 - this.T * 3.1) * Math.sin(Math.PI * Math.min(1, (x - PXt[3]) / Math.max(0.1, PXt[6] - PXt[3])));
          else if (x > PXt[6]) zs += 0.03 * S.y2 * Math.sin(x * 1.1 - this.T * 1.7);
        }
        this.tr[i] = tr; this.zb[i] = zb; this.zs[i] = Math.min(S.tipe === 3 && x > PXt[1] && x < PXt[2] ? S.hn + S.Cc * S.bo : 9999, Math.max(zb + 0.05, zs)); // tipe 3: di dalam tubuh air lewat lubang
      }
      for (let j = 1; j <= NZ; j++) for (let i = 1; i <= NX; i++) {
        const z = this.z[j]; let v;
        if (z <= this.zb[i]) v = 1; else if (S.bo > 0 && z >= S.hn + S.bo && z <= this.tr[i]) v = 2; else if (z >= this.zs[i]) v = 5; else if (i === 1) v = 3; else if (i === NX) v = 4; else v = 0;
        this.gk[this.idx(j, i)] = v;
      }
      this.jb = []; for (let i = 1; i <= NX; i++) { let jb = 0; for (let j = 1; j <= NZ; j++) if (this.gk[this.idx(j, i)] === 1) { jb = j - 1; break; } this.jb[i] = jb; }
    }
    psi0(j, i) { return Math.min(1, Math.max(0, (this.z[j] - this.zb[i]) / Math.max(0.01, this.zs[i] - this.zb[i]))); }
    kecepatan() {
      const S = this.S, G = this.gk, p = this.psi, qf = S.qs * this.f;
      for (let j = 1; j <= NZ; j++) for (let i = 1; i <= NX; i++) {
        const k = this.idx(j, i), gg = G[k];
        if (gg === 1 || gg === 2 || gg === 5 || j === 1 || j === NZ) { this.u[k] = 0; this.w[k] = 0; continue; }
        this.u[k] = qf * (p[k - NX] - p[k + NX]) / (2 * S.dz);
        if (i === 1) this.w[k] = 0;
        else if (i === NX) this.w[k] = -qf * (p[k] - p[k - 1]) / S.dx;
        else this.w[k] = -qf * (p[k + 1] - p[k - 1]) / (2 * S.dx);
      }
    }
    langkahWaktu() {
      const S = this.S, P = this.par, G = this.gk, ps = this.psi, ze = this.zeta;
      // Δt otomatis (sel B3)
      let um = 0, wm = 0; for (let k = 0; k < ps.length; k++) { um = Math.max(um, Math.abs(this.u[k])); wm = Math.max(wm, Math.abs(this.w[k])); }
      const DT = 0.8 / (um / S.dx + (wm + this.WS) / S.dz + 2 * P.NUT * (S.ax + S.az) + 1e-9); this.DT = DT;
      this.T += DT; this.langkah++;
      this.geom();
      const qf = S.qs * this.f;
      // ψ: SOR merah hitam
      for (let warna = 0; warna < 2; warna++) for (let j = 1; j <= NZ; j++) for (let i = 1; i <= NX; i++) {
        if (((i + j) & 1) !== warna) continue;
        const k = this.idx(j, i), gg = G[k];
        if (j === 1 || j === NZ) { ps[k] = gg === 1 ? 0 : 1; continue; }
        if (i === 1) { ps[k] = gg === 1 ? 0 : gg === 3 ? this.psi0(j, i) : 1; continue; }
        if (i === NX) { ps[k] = gg === 1 ? 0 : gg === 4 ? ps[k - 1] : 1; continue; }
        if (gg === 0) ps[k] = (1 - P.OMEGA) * ps[k] + P.OMEGA * ((ps[k - 1] + ps[k + 1]) * S.ax + (ps[k - NX] + ps[k + NX]) * S.az + ze[k] / S.qs) / (2 * S.ax + 2 * S.az);
        else ps[k] = gg === 1 ? 0 : gg === 4 ? ps[k - 1] : gg === 3 ? this.psi0(j, i) : 1;
      }
      this.kecepatan();
      // ζ dan C eksplisit
      const zO = Float64Array.from(ze), cO = Float64Array.from(this.C);
      for (let j = 2; j < NZ; j++) for (let i = 1; i <= NX; i++) {
        const k = this.idx(j, i), gg = G[k];
        if (i === 1) { ze[k] = 0; this.C[k] = gg === 3 ? P.CIN : 0; continue; }
        if (i === NX) { ze[k] = gg === 4 ? zO[k - 1] : 0; this.C[k] = gg === 4 ? cO[k - 1] : 0; continue; }
        const u = this.u[k], w = this.w[k];
        if (gg === 0) {
          const adv = -(Math.max(u, 0) * (zO[k] - zO[k - 1]) + Math.min(u, 0) * (zO[k + 1] - zO[k])) / S.dx - (Math.max(w, 0) * (zO[k] - zO[k + NX]) + Math.min(w, 0) * (zO[k - NX] - zO[k])) / S.dz;
          const dif = P.NUT * ((zO[k - 1] + zO[k + 1] - 2 * zO[k]) * S.ax + (zO[k - NX] + zO[k + NX] - 2 * zO[k]) * S.az);
          ze[k] = zO[k] + DT * (adv + dif);
          const vs = w - this.WS;
          const advc = -(Math.max(u, 0) * (cO[k] - cO[k - 1]) + Math.min(u, 0) * (cO[k + 1] - cO[k])) / S.dx - (Math.max(vs, 0) * (cO[k] - cO[k + NX]) + Math.min(vs, 0) * (cO[k - NX] - cO[k])) / S.dz;
          const difc = P.NUT * ((cO[k - 1] + cO[k + 1] - 2 * cO[k]) * S.ax + (cO[k - NX] + cO[k + NX] - 2 * cO[k]) * S.az);
          this.C[k] = Math.max(0, cO[k] + DT * (advc + difc));
        } else if (gg === 1 || gg === 2) {
          let t = 0; const pc = ps[k];
          if (G[k - NX] === 0) t += (ps[k - NX] - pc) * S.az; if (G[k + NX] === 0) t += (ps[k + NX] - pc) * S.az;
          if (G[k - 1] === 0) t += (ps[k - 1] - pc) * S.ax; if (G[k + 1] === 0) t += (ps[k + 1] - pc) * S.ax;
          ze[k] = -2 * qf * t; this.C[k] = 0;
        } else if (gg === 4) { ze[k] = zO[k - 1]; this.C[k] = cO[k - 1]; }
        else if (gg === 3) { ze[k] = 0; this.C[k] = P.CIN; }
        else { ze[k] = 0; this.C[k] = 0; }
      }
      endapkan(this, DT, P);
    }
    // nilai tampilan sel: {jenis: 'bangunan'|'tanah'|'udara'|'endapan'|'buih'|'air', v}
    sel(j, i, tampil) {
      const S = this.S, k = this.idx(j, i), gg = this.gk[k], x = this.x[i], z = this.z[j];
      if (gg === 1 || gg === 2) return { j: x >= S.xu - S.dx && x <= S.xt + S.Ls + 3 * S.dx ? 'bangunan' : 'tanah' };
      if (gg === 5) return { j: 'udara' };
      const buih = this.par.DIN && gg === 0 && x >= this.PXt[2] && x <= this.PXt[6] && z >= this.zs[i] - 0.45 * Math.max(0.3, S.y2 - S.y1) && Math.floor(Math.abs(x * 5.3 + z * 11.7 + this.T * 4.1)) % 3 === 0;
      if (buih) return { j: 'buih' };
      if (z - this.zb[i] < this.dep[i]) return { j: 'endapan' };
      const v = tampil === 1 ? Math.hypot(this.u[k], this.w[k]) : tampil === 2 ? this.C[k] : tampil === 3 ? Math.floor(this.psi[k] * 20) % 2 : this.zeta[k];
      return { j: 'air', v };
    }
  }

  // ---------------- model atas ----------------
  class Atas {
    constructor(A, KT, par) { this.par = Object.assign({}, PAR0, par || {}); this.WS = kecEndap(this.par.DSED); const tb = tabelB(A, KT); this.S = tb.S; this.A = tb.At; this.reset(); }
    idx(j, i) { return (j - 1) * MX + (i - 1); }
    reset() {
      const A = this.A, n = MX * MY; this.T = 0; this.langkah = 0;
      this.psi = new Float64Array(n); this.zeta = new Float64Array(n); this.u = new Float64Array(n); this.v = new Float64Array(n); this.C = new Float64Array(n); this.E = new Float64Array(n);
      this.gk = new Int8Array(n); this.x = []; this.y = []; this.hw = []; this.hx = []; this.qx = [];
      for (let i = 1; i <= MX; i++) {
        const x = (i - 0.5) * A.dx; this.x[i] = x;
        this.hw[i] = x < A.xs - A.Lt ? A.Bu / 2 : x < A.xs ? A.Bs / 2 + (A.Bu - A.Bs) / 2 * (A.xs - x) / A.Lt : x <= A.xs + A.Lp ? A.Bs / 2 : x < A.xs + A.Lp + A.Le ? A.Bs / 2 + (A.Bd - A.Bs) / 2 * (x - A.xs - A.Lp) / A.Le : A.Bd / 2;
        this.hx[i] = this.par.kedalaman ? Math.max(0.15, this.par.kedalaman(x, A)) : A.h; // kedalaman tiap penampang (dari tampak samping bila diberikan); tanpa itu sama dengan Excel (h tetap)
      }
      if (this.par.kedalaman) { // dihaluskan (rata rata 5 kolom, dua kali) dan tidak lebih tipis dari 0,35 kedalaman kritis, supaya pancaran tipis di kaki tidak membuat lonjakan di dinding
        for (let n = 0; n < 2; n++) { const h0 = this.hx.slice(); for (let i = 1; i <= MX; i++) { let sm = 0, c = 0; for (let k = Math.max(1, i - 2); k <= Math.min(MX, i + 2); k++) { sm += h0[k]; c++; } this.hx[i] = sm / c; } }
        for (let i = 1; i <= MX; i++) { const qu = A.qh * A.h / (2 * this.hw[i]); this.hx[i] = Math.max(this.hx[i], 0.35 * Math.cbrt(qu * qu / 9.81)); }
      }
      for (let i = 1; i <= MX; i++) this.qx[i] = A.qh * A.h / this.hx[i];
      for (let j = 1; j <= MY; j++) this.y[j] = A.W / 2 - (j - 0.5) * A.dy;
      for (let j = 1; j <= MY; j++) for (let i = 1; i <= MX; i++) {
        const y = this.y[j], x = this.x[i], hw = this.hw[i], s = y + A.Bs / 2;
        const pier = x >= A.xs && x <= A.xs + A.Lp && A.ng > 1 && s > 0 && s < A.Bs && (s % (A.Bg + A.tp)) >= A.Bg && Math.floor(s / (A.Bg + A.tp)) + 1 <= A.ng - 1;
        const v = y >= hw ? 2 : y <= -hw ? 1 : pier ? 6 : i === 1 ? 3 : i === MX ? 4 : 0;
        const k = this.idx(j, i); this.gk[k] = v;
        this.psi[k] = v === 1 ? 0 : v === 2 ? 1 : v === 6 ? this.psip(j) : this.psi0(j, i);
      }
      this.kecepatan();
    }
    psi0(j, i) { return Math.min(1, Math.max(0, (this.y[j] + this.hw[i]) / (2 * this.hw[i]))); }
    psip(j) { const A = this.A, s = this.y[j] + A.Bs / 2; return (Math.floor(s / (A.Bg + A.tp)) + 1) / A.ng; }
    kecepatan() {
      const A = this.A, G = this.gk, p = this.psi;
      for (let j = 1; j <= MY; j++) for (let i = 1; i <= MX; i++) {
        const k = this.idx(j, i), gg = G[k];
        if (gg === 1 || gg === 2 || gg === 6 || j === 1 || j === MY) { this.u[k] = 0; this.v[k] = 0; continue; }
        this.u[k] = this.qx[i] * (p[k - MX] - p[k + MX]) / (2 * A.dy);
        this.v[k] = i === 1 || i === MX ? 0 : -this.qx[i] * (p[k + 1] - p[k - 1]) / (2 * A.dx);
      }
    }
    langkahWaktu() {
      const A = this.A, P = this.par, G = this.gk, ps = this.psi, ze = this.zeta;
      let um = 0, vm = 0; for (let k = 0; k < ps.length; k++) { um = Math.max(um, Math.abs(this.u[k])); vm = Math.max(vm, Math.abs(this.v[k])); }
      const DT = 0.8 / (um / A.dx + vm / A.dy + 2 * P.NUT * (A.ax + A.ay) + 1e-9); this.DT = DT; this.T += DT; this.langkah++;
      for (let warna = 0; warna < 2; warna++) for (let j = 1; j <= MY; j++) for (let i = 1; i <= MX; i++) {
        if (((i + j) & 1) !== warna) continue;
        const k = this.idx(j, i), gg = G[k];
        if (j === 1 || j === MY) { ps[k] = gg === 1 ? 0 : 1; continue; }
        if (i === 1) { ps[k] = gg === 1 ? 0 : gg === 2 ? 1 : this.psi0(j, i); continue; }
        if (i === MX) { ps[k] = gg === 1 ? 0 : gg === 2 ? 1 : ps[k - 1]; continue; }
        if (gg === 0) ps[k] = (1 - P.OMEGA) * ps[k] + P.OMEGA * ((ps[k - 1] + ps[k + 1]) * A.ax + (ps[k - MX] + ps[k + MX]) * A.ay + ze[k] / this.qx[i]) / (2 * A.ax + 2 * A.ay);
        else ps[k] = gg === 1 ? 0 : gg === 2 ? 1 : gg === 6 ? this.psip(j) : gg === 4 ? ps[k - 1] : this.psi0(j, i);
      }
      this.kecepatan();
      const zO = Float64Array.from(ze), cO = Float64Array.from(this.C);
      for (let j = 2; j < MY; j++) for (let i = 1; i <= MX; i++) {
        const k = this.idx(j, i), gg = G[k];
        if (i === 1) { ze[k] = 0; this.C[k] = gg === 3 ? P.CIN : 0; continue; }
        if (i === MX) { ze[k] = gg === 4 ? zO[k - 1] : 0; this.C[k] = gg === 4 ? cO[k - 1] : 0; continue; }
        const u = this.u[k], v = this.v[k];
        if (gg === 0) {
          const adv = -(Math.max(u, 0) * (zO[k] - zO[k - 1]) + Math.min(u, 0) * (zO[k + 1] - zO[k])) / A.dx - (Math.max(v, 0) * (zO[k] - zO[k + MX]) + Math.min(v, 0) * (zO[k - MX] - zO[k])) / A.dy;
          const dif = P.NUT * ((zO[k - 1] + zO[k + 1] - 2 * zO[k]) * A.ax + (zO[k - MX] + zO[k + MX] - 2 * zO[k]) * A.ay);
          ze[k] = zO[k] + DT * (adv + dif);
          const advc = -(Math.max(u, 0) * (cO[k] - cO[k - 1]) + Math.min(u, 0) * (cO[k + 1] - cO[k])) / A.dx - (Math.max(v, 0) * (cO[k] - cO[k + MX]) + Math.min(v, 0) * (cO[k - MX] - cO[k])) / A.dy;
          const difc = P.NUT * ((cO[k - 1] + cO[k + 1] - 2 * cO[k]) * A.ax + (cO[k - MX] + cO[k + MX] - 2 * cO[k]) * A.ay);
          this.C[k] = Math.max(0, cO[k] + DT * (advc + difc - this.WS / this.hx[i] * cO[k]));
          this.E[k] += DT * P.MORF * this.WS * P.CVOL / (1 - P.POR) * this.C[k];
        } else if (gg === 1 || gg === 2 || gg === 6) {
          let t = 0; const pc = ps[k];
          if (G[k - MX] === 0) t += (ps[k - MX] - pc) * A.ay; if (G[k + MX] === 0) t += (ps[k + MX] - pc) * A.ay;
          if (G[k - 1] === 0) t += (ps[k - 1] - pc) * A.ax; if (G[k + 1] === 0) t += (ps[k + 1] - pc) * A.ax;
          ze[k] = -2 * this.qx[i] * t; this.C[k] = 0;
        } else if (gg === 4) { ze[k] = zO[k - 1]; this.C[k] = cO[k - 1]; }
        else if (gg === 3) { ze[k] = 0; this.C[k] = P.CIN; }
        else { ze[k] = 0; this.C[k] = 0; }
      }
    }
    sel(j, i, tampil) {
      const A = this.A, k = this.idx(j, i), gg = this.gk[k], x = this.x[i];
      if (gg === 1 || gg === 2 || gg === 6) return { j: x >= A.xs && x <= A.xs + A.Lp ? 'bangunan' : 'lahan' };
      const v = tampil === 1 ? Math.hypot(this.u[k], this.v[k]) : tampil === 2 ? this.C[k] : tampil === 3 ? Math.floor(this.psi[k] * 20) % 2 : tampil === 4 ? this.zeta[k] : this.E[k];
      return { j: 'air', v };
    }
  }

  // ---------------- model profil (tampak samping mengikuti gambar bangunan) ----------------
  // Persamaan sama dengan model Samping (ψ–ζ, upwind, dinding Thom, sedimen), tetapi batas padat dan muka air
  // diambil dari garis gambar bangunan yang dipilih (90_BANTU_GAMBAR), grid lebih rapat, dan ψ diselesaikan
  // beberapa sapuan SOR per langkah agar cepat stabil.
  // o: {x0, x1, z0, z1, nx, nz, dasar(x): elevasi padat, atapLubang(x): elevasi bawah tubuh di atas lubang atau null,
  //     muka(x, f): muka air pada fraksi debit f, q: debit satuan desain (m²/s), DIN}
  class Profil {
    constructor(o, par) {
      this.o = o; this.par = Object.assign({}, PAR0, par || {}); this.WS = kecEndap(this.par.DSED);
      this.NX = o.nx || 150; this.NZ = o.nz || 60; this.dx = (o.x1 - o.x0) / this.NX; this.dz = (o.z1 - o.z0) / this.NZ;
      this.ax = 1 / (this.dx * this.dx); this.az = 1 / (this.dz * this.dz); this.q = Math.max(0.05, o.q);
      this.reset();
    }
    idx(j, i) { return (j - 1) * this.NX + (i - 1); }
    reset() {
      const n = this.NX * this.NZ; this.T = 0; this.langkah = 0; this.riwayat = [];
      this.psi = new Float64Array(n); this.zeta = new Float64Array(n); this.u = new Float64Array(n); this.w = new Float64Array(n); this.C = new Float64Array(n);
      this.gk = new Int8Array(n); this.dep = new Float64Array(this.NX + 1);
      this.x = []; this.z = []; for (let i = 1; i <= this.NX; i++) this.x[i] = this.o.x0 + (i - 0.5) * this.dx; for (let j = 1; j <= this.NZ; j++) this.z[j] = this.o.z1 - (j - 0.5) * this.dz;
      this.zb = []; this.zh = []; for (let i = 1; i <= this.NX; i++) { this.zb[i] = this.o.dasar(this.x[i]); const a = this.o.atapLubang ? this.o.atapLubang(this.x[i]) : null; this.zh[i] = a; }
      this.geom();
      for (let j = 1; j <= this.NZ; j++) for (let i = 1; i <= this.NX; i++) { const k = this.idx(j, i), g0 = this.gk[k]; this.psi[k] = g0 === 1 ? 0 : g0 === 5 || g0 === 2 ? 1 : this.psi0(j, i); }
      for (let n2 = 0; n2 < 40; n2++) this.sor();
      this.kecepatan();
    }
    fQ() { return fQ(this.T, this.par.DIN); }
    geom() {
      const f = this.fQ(); this.f = f; const NX = this.NX, NZ = this.NZ;
      this.zs = []; for (let i = 1; i <= NX; i++) this.zs[i] = Math.max(this.zb[i] + 0.02, this.o.muka(this.x[i], f, this.T));
      for (let j = 1; j <= NZ; j++) for (let i = 1; i <= NX; i++) {
        const z = this.z[j]; let v;
        const lub = this.zh[i];
        if (z <= this.zb[i]) v = 1;
        else if (lub !== null && lub !== undefined && z >= lub) v = 2; // tubuh bendungan di atas lubang
        else if (z >= this.zs[i]) v = 5; else if (i === 1) v = 3; else if (i === NX) v = 4; else v = 0;
        this.gk[this.idx(j, i)] = v;
      }
      this.jb = []; for (let i = 1; i <= NX; i++) { let jb = 0; for (let j = 1; j <= NZ; j++) if (this.gk[this.idx(j, i)] === 1) { jb = j - 1; break; } this.jb[i] = jb; }
    }
    psi0(j, i) { const atas = this.zh[i] !== null && this.zh[i] !== undefined ? Math.min(this.zh[i], this.zs[i]) : this.zs[i]; return Math.min(1, Math.max(0, (this.z[j] - this.zb[i]) / Math.max(0.01, atas - this.zb[i]))); }
    sor() {
      const P = this.par, G = this.gk, ps = this.psi, ze = this.zeta, NX = this.NX, NZ = this.NZ, ax = this.ax, az = this.az, qf = this.q * this.f;
      for (let warna = 0; warna < 2; warna++) for (let j = 1; j <= NZ; j++) for (let i = 1; i <= NX; i++) {
        if (((i + j) & 1) !== warna) continue;
        const k = this.idx(j, i), gg = G[k];
        if (j === 1 || j === NZ) { ps[k] = gg === 1 ? 0 : 1; continue; }
        if (i === 1) { ps[k] = gg === 1 ? 0 : gg === 3 ? this.psi0(j, i) : 1; continue; }
        if (i === NX) { ps[k] = gg === 1 ? 0 : gg === 4 ? ps[k - 1] : 1; continue; }
        if (gg === 0) ps[k] = (1 - P.OMEGA) * ps[k] + P.OMEGA * ((ps[k - 1] + ps[k + 1]) * ax + (ps[k - NX] + ps[k + NX]) * az + ze[k] / qf) / (2 * ax + 2 * az);
        else ps[k] = gg === 1 ? 0 : gg === 4 ? ps[k - 1] : gg === 3 ? this.psi0(j, i) : 1;
      }
    }
    kecepatan() {
      const G = this.gk, p = this.psi, qf = this.q * this.f, NX = this.NX, NZ = this.NZ;
      for (let j = 1; j <= NZ; j++) for (let i = 1; i <= NX; i++) {
        const k = this.idx(j, i), gg = G[k];
        if (gg !== 0 && gg !== 3 && gg !== 4 || j === 1 || j === NZ) { this.u[k] = 0; this.w[k] = 0; continue; }
        this.u[k] = qf * (p[k - NX] - p[k + NX]) / (2 * this.dz);
        if (i === 1) this.w[k] = 0; else if (i === NX) this.w[k] = -qf * (p[k] - p[k - 1]) / this.dx; else this.w[k] = -qf * (p[k + 1] - p[k - 1]) / (2 * this.dx);
      }
    }
    langkahWaktu() {
      const P = this.par, G = this.gk, ps = this.psi, ze = this.zeta, NX = this.NX, NZ = this.NZ, ax = this.ax, az = this.az;
      let um = 0, wm = 0; for (let k = 0; k < ps.length; k++) { um = Math.max(um, Math.abs(this.u[k])); wm = Math.max(wm, Math.abs(this.w[k])); }
      const DT = Math.min(0.5, 0.8 / (um / this.dx + (wm + this.WS) / this.dz + 2 * P.NUT * (ax + az) + 1e-9)); this.DT = DT;
      this.T += DT; this.langkah++;
      this.geom();
      for (let n2 = 0; n2 < 3; n2++) this.sor();
      this.kecepatan();
      const qf = this.q * this.f;
      const zO = Float64Array.from(ze), cO = Float64Array.from(this.C);
      for (let j = 2; j < NZ; j++) for (let i = 1; i <= NX; i++) {
        const k = this.idx(j, i), gg = G[k];
        if (i === 1) { ze[k] = 0; this.C[k] = gg === 3 ? P.CIN : 0; continue; }
        if (i === NX) { ze[k] = gg === 4 ? zO[k - 1] : 0; this.C[k] = gg === 4 ? cO[k - 1] : 0; continue; }
        const u = this.u[k], w = this.w[k];
        if (gg === 0) {
          const adv = -(Math.max(u, 0) * (zO[k] - zO[k - 1]) + Math.min(u, 0) * (zO[k + 1] - zO[k])) / this.dx - (Math.max(w, 0) * (zO[k] - zO[k + NX]) + Math.min(w, 0) * (zO[k - NX] - zO[k])) / this.dz;
          const dif = P.NUT * ((zO[k - 1] + zO[k + 1] - 2 * zO[k]) * ax + (zO[k - NX] + zO[k + NX] - 2 * zO[k]) * az);
          ze[k] = zO[k] + DT * (adv + dif);
          const vs = w - this.WS;
          const advc = -(Math.max(u, 0) * (cO[k] - cO[k - 1]) + Math.min(u, 0) * (cO[k + 1] - cO[k])) / this.dx - (Math.max(vs, 0) * (cO[k] - cO[k + NX]) + Math.min(vs, 0) * (cO[k - NX] - cO[k])) / this.dz;
          const difc = P.NUT * ((cO[k - 1] + cO[k + 1] - 2 * cO[k]) * ax + (cO[k - NX] + cO[k + NX] - 2 * cO[k]) * az);
          this.C[k] = Math.max(0, cO[k] + DT * (advc + difc));
        } else if (gg === 1 || gg === 2) {
          let t = 0; const pc = ps[k];
          if (G[k - NX] === 0) t += (ps[k - NX] - pc) * az; if (G[k + NX] === 0) t += (ps[k + NX] - pc) * az;
          if (G[k - 1] === 0) t += (ps[k - 1] - pc) * ax; if (G[k + 1] === 0) t += (ps[k + 1] - pc) * ax;
          ze[k] = -2 * qf * t; this.C[k] = 0;
        } else if (gg === 4) { ze[k] = zO[k - 1]; this.C[k] = cO[k - 1]; }
        else if (gg === 3) { ze[k] = 0; this.C[k] = P.CIN; }
        else { ze[k] = 0; this.C[k] = 0; }
      }
      // endapan dibatasi setengah kedalaman air setempat (agar tidak tumbuh tanpa batas)
      endapkan(this, DT, P);
      this.riwayat.push([this.T, this.f]); if (this.riwayat.length > 4000) this.riwayat.splice(0, 1000);
    }
    // nilai medan pada sel (untuk warna)
    nilai(j, i, tampil) {
      const k = this.idx(j, i);
      return tampil === 1 ? Math.hypot(this.u[k], this.w[k]) : tampil === 2 ? this.C[k] : tampil === 3 ? this.psi[k] : this.zeta[k];
    }
    basah(j, i) { const g0 = this.gk[this.idx(j, i)]; return g0 === 0 || g0 === 3 || g0 === 4; }
    // kecepatan di titik sembarang (interpolasi bilinear), untuk partikel
    kec(x, z) {
      const fi = (x - this.o.x0) / this.dx + 0.5, fj = (this.o.z1 - z) / this.dz + 0.5;
      const i0 = Math.floor(fi), j0 = Math.floor(fj); if (i0 < 1 || j0 < 1 || i0 >= this.NX || j0 >= this.NZ) return null;
      const a = fi - i0, b = fj - j0; let u = 0, w = 0, s = 0;
      for (const [di, dj, c] of [[0, 0, (1 - a) * (1 - b)], [1, 0, a * (1 - b)], [0, 1, (1 - a) * b], [1, 1, a * b]]) {
        const k = this.idx(j0 + dj, i0 + di); if (!this.basah(j0 + dj, i0 + di)) continue; u += c * this.u[k]; w += c * this.w[k]; s += c;
      }
      return s > 0.2 ? [u / s, w / s] : null;
    }
  }

  const api = { Samping, Atas, Profil, tabelB, NX, NZ, MX, MY, kecEndap };
  if (typeof module !== 'undefined') module.exports = api; else root.CFD = api;
})(this);

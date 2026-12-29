/* Membuka file .xlsm buatan Excel asli langsung di browser: isi sel, tombol, kode makro, dan rancangan UserForm.
   File dibaca di komputer sendiri dan tidak dikirim ke mana pun. */
var BERKAS = (function () {
  "use strict";
  const B = typeof BUKU !== "undefined" ? BUKU : require("./buku.js");
  class Tolak extends Error { constructor(m, k) { super(m); this.kode = k; } }
  const U8 = x => x instanceof Uint8Array ? x : new Uint8Array(x), utf = new TextDecoder("utf-8"), DV = u => new DataView(u.buffer, u.byteOffset, u.byteLength);

  /* ---------- ZIP ---------- */
  async function kempis(u) { const s = new Blob([u]).stream().pipeThrough(new DecompressionStream("deflate-raw")); return new Uint8Array(await new Response(s).arrayBuffer()); }
  function zip(u) {
    const d = DV(u); let e = -1; for (let i = u.length - 22; i >= Math.max(0, u.length - 66000); i--) if (d.getUint32(i, true) === 0x06054b50) { e = i; break; } if (e < 0) throw new Tolak("File ini rusak atau belum selesai diunduh. Simpan ulang dari Excel, lalu kirim lagi.", "rusak");
    const F = new Map(); let p = d.getUint32(e + 16, true); const n = d.getUint16(e + 10, true);
    for (let i = 0; i < n && p + 46 <= u.length && d.getUint32(p, true) === 0x02014b50; i++) { const m = d.getUint16(p + 10, true), c = d.getUint32(p + 20, true), nl = d.getUint16(p + 28, true), x = d.getUint16(p + 30, true), k = d.getUint16(p + 32, true), o = d.getUint32(p + 42, true); F.set(utf.decode(u.subarray(p + 46, p + 46 + nl)).replace(/^\//, "").toLowerCase(), { m, c, o, b: d.getUint32(p + 24, true) }); p += 46 + nl + x + k; }
    const ambil = async nm => { const f = F.get(nm.toLowerCase()); if (!f) return null; if (f.b > 6e7) throw new Tolak("File ini terlalu besar.", "besar"); const a = f.o + 30 + d.getUint16(f.o + 26, true) + d.getUint16(f.o + 28, true), r = u.subarray(a, a + f.c); return f.m === 0 ? r : kempis(r); };
    return { nama: [...F.keys()], ambil, teks: async nm => { const r = await ambil(nm); return r ? utf.decode(r) : ""; } };
  }

  /* ---------- XML seperlunya ---------- */
  const urai = s => s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (a, k) => k[0] === "#" ? String.fromCodePoint(k[1].toLowerCase() === "x" ? parseInt(k.slice(2), 16) : +k.slice(1)) : { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'", nbsp: " " }[k] || a);
  const atr = s => { const o = {}; for (const m of s.matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) o[m[1]] = urai(m[2] !== undefined ? m[2] : m[3]); return o; };
  /* semua elemen bernama n: { a: atribut, i: isi } */
  function* el(x, n) { const re = new RegExp(`<(?:\\w+:)?${n}(?=[\\s/>])((?:[^>"']|"[^"]*"|'[^']*')*?)(/?)>`, "g"); let m; while ((m = re.exec(x))) { if (m[2]) { yield { a: atr(m[1]), i: "", p: m.index }; continue; } const t = new RegExp(`</(?:\\w+:)?${n}\\s*>`, "g"); t.lastIndex = re.lastIndex; const z = t.exec(x); yield { a: atr(m[1]), i: x.slice(re.lastIndex, z ? z.index : x.length), p: m.index }; if (z) re.lastIndex = t.lastIndex; } }
  const satu = (x, n) => el(x, n).next().value;
  const jalur = (dari, ke) => { if (ke[0] === "/") return ke.slice(1); const p = dari.split("/").slice(0, -1); ke.split("/").forEach(s => s === ".." ? p.pop() : s !== "." && p.push(s)); return p.join("/"); };
  async function hubungan(z, f) { const p = f.split("/"), n = p.pop(), x = await z.teks([...p, "_rels", n + ".rels"].join("/")), o = {}; for (const r of el(x, "Relationship")) o[r.a.Id] = { t: (r.a.Type || "").split("/").pop(), ke: r.a.TargetMode === "External" ? "" : jalur(f, r.a.Target || "") }; return o; }

  /* ---------- lembar kerja ---------- */
  const TEMA = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"], INDEKS = { 2: "FF0000", 3: "00FF00", 4: "0000FF", 5: "FFFF00", 6: "FF00FF", 7: "00FFFF", 8: "000000", 9: "FFFFFF", 10: "FF0000", 11: "00FF00", 12: "0000FF", 13: "FFFF00" };
  const warna = c => { if (!c) return null; const a = c.a; let h = a.rgb ? a.rgb.slice(-6) : a.theme !== undefined ? TEMA[+a.theme] : a.indexed !== undefined ? INDEKS[+a.indexed] : null; if (!h) return null; const t = +a.tint || 0; if (t) h = h.match(/../g).map(q => { const v = parseInt(q, 16); return Math.max(0, Math.min(255, Math.round(t < 0 ? v * (1 + t) : v + (255 - v) * t))).toString(16).padStart(2, "0"); }).join(""); return "#" + h.toLowerCase(); };
  const BAWAAN = { 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 14: "dd/mm/yyyy", 15: "dd-mmm-yy", 16: "dd-mmm", 17: "mmm-yy", 18: "hh:mm AM/PM", 19: "hh:mm:ss AM/PM", 20: "hh:mm", 21: "hh:mm:ss", 22: "dd/mm/yyyy hh:mm", 37: "#,##0", 38: "#,##0", 39: "#,##0.00", 40: "#,##0.00", 41: "#,##0", 42: "#,##0", 43: "#,##0.00", 44: "#,##0.00", 45: "mm:ss", 49: "@" };
  const pola = f => { if (!f || /^general$/i.test(f)) return null; const s = f.replace(/\[[^\]]*\]/g, "").split(";")[0].replace(/\\(.)/g, "$1").replace(/"[^"]*"|_.|\*./g, "").trim(); if (s === "@") return "@"; if (/[dyh]|mm/i.test(s) && !/[#0]/.test(s)) return s; if (/%/.test(s)) return /\.0/.test(s) ? "0.00%" : "0%"; if (/#,##0/.test(s)) return /\.0/.test(s) ? "#,##0.00" : "#,##0"; return /^0(\.0+)?$/.test(s) ? s : null; };
  async function gaya(z) {
    const x = await z.teks("xl/styles.xml"); if (!x) return []; const nf = {}; for (const n of el(x, "numFmt")) nf[n.a.numFmtId] = n.a.formatCode;
    const blok = (n, k) => { const b = satu(x, n); return b ? [...el(b.i, k)] : []; }, F = blok("fonts", "font").map(f => { const o = {}, s = satu(f.i, "sz"), c = warna(satu(f.i, "color")); if (/<b(\s*\/|>| val="1")/.test(f.i)) o.b = 1; if (/<i(\s*\/|>)/.test(f.i)) o.i = 1; if (/<u[\s/>]/.test(f.i)) o.u = 1; if (s && +s.a.val !== 11) o.fs = +s.a.val; if (c && c !== "#000000") o.fg = c; return o; }), L = blok("fills", "fill").map(f => { const p = satu(f.i, "patternFill"); return p && p.a.patternType === "solid" ? warna(satu(p.i, "fgColor")) : null; }), D = blok("borders", "border").map(b => /style="(?!none)/.test(b.i));
    return blok("cellXfs", "xf").map(q => { const g = { ...(F[+q.a.fontId] || {}) }, n = pola(nf[q.a.numFmtId] || BAWAAN[q.a.numFmtId]), al = satu(q.i, "alignment"); if (n) g.nf = n; if (L[+q.a.fillId]) g.bg = L[+q.a.fillId]; if (D[+q.a.borderId]) g.bd = 1; if (al && al.a.horizontal === "center") g.al = "tengah"; if (al && al.a.horizontal === "right") g.al = "kanan"; return g; });
  }
  const bersihMac = m => (m || "").replace(/^.*!/, "").replace(/^'|'$/g, "").trim();
  async function lembarKerja(z, cat) {
    const wb = await z.teks("xl/workbook.xml"); if (!wb) throw new Tolak("File ini bukan file Excel yang bisa dibaca.", "rusak"); const R = await hubungan(z, "xl/workbook.xml"), G = await gaya(z), ss = [...el(await z.teks("xl/sharedStrings.xml"), "si")].map(s => [...el(s.i.replace(/<rPh[\s\S]*?<\/rPh>/g, ""), "t")].map(t => urai(t.i)).join("")), W = [], kode = [];
    for (const s of el((satu(wb, "sheets") || { i: "" }).i, "sheet")) {
      const r = R[s.a["r:id"]]; if (!r || r.t !== "worksheet") continue; const L = B.baru("x", [s.a.name]).lembar[0], x = await z.teks(r.ke), pr = satu(x, "sheetPr"); if (s.a.state && s.a.state !== "visible") L.sembunyi = true;
      for (const c of el((satu(x, "cols") || { i: "" }).i, "col")) if (+c.a.min < 80) for (let i = +c.a.min; i <= Math.min(+c.a.max, 80); i++) L.lebar[i] = Math.max(8, Math.round(c.a.width * 7 + 5));
      let n = 0; for (const c of el((satu(x, "sheetData") || { i: "" }).i, "c")) {
        const q = B.bacaRange(c.a.r || ""); if (!q || ++n > 30000) continue; const v = satu(c.i, "v"), f = satu(c.i, "f"), g = G[+c.a.s || 0], o = {}; let w = v ? urai(v.i) : undefined;
        if (c.a.t === "s") w = ss[+w]; else if (c.a.t === "inlineStr") w = [...el(c.i, "t")].map(t => urai(t.i)).join(""); else if (c.a.t === "b") w = w === "1"; else if (c.a.t === "e") w = { galat: w }; else if (c.a.t !== "str" && w !== undefined) w = +w;
        if (w !== undefined && w !== "") o.v = w; if (f && f.i && c.a.t !== "e") o.f = "=" + urai(f.i); if (g && Object.keys(g).length) o.g = { ...g }; if (Object.keys(o).length) L.sel[q.r1 + "," + q.c1] = o;
      }
      const H = await hubungan(z, r.ke), kiri = c => { let t = 0; for (let i = 1; i <= c; i++) t += L.lebar[i] || 64; return t; }, tambah = (cap, mac, a, ax) => L.btn.push({ no: L.btn.length + 1, cap: cap || "Button", mac: bersihMac(mac), ...(ax ? { ax } : {}), x: Math.round(kiri(a[0]) + a[1]), y: Math.round(a[2] * 20 + a[3]), w: Math.max(24, Math.round(kiri(a[4]) + a[5] - kiri(a[0]) - a[1])), h: Math.max(16, Math.round(a[6] * 20 + a[7] - a[2] * 20 - a[3])) });
      /* tombol Form Control ada di gambar VML, bentuk biasa (Shape) ada di drawing */
      for (const h of Object.values(H)) if (h.t === "vmlDrawing") for (const p of el(await z.teks(h.ke), "shape")) { const c = satu(p.i, "ClientData"); if (!c || c.a.ObjectType !== "Button") continue; const m = satu(c.i, "FmlaMacro"), a = satu(c.i, "Anchor"), t = satu(p.i, "textbox"), A = a ? a.i.split(",").map(Number) : []; tambah(t ? urai(t.i.replace(/<[^>]+>/g, "")).replace(/\s+/g, " ").trim() : "", m ? urai(m.i) : "", A.length === 8 ? A : [1, 0, 1, 0, 3, 0, 3, 0]); }
      for (const h of Object.values(H)) if (h.t === "drawing") for (const t of ["twoCellAnchor", "oneCellAnchor"]) for (const p of el(await z.teks(h.ke), t)) { const jg = t => { const q = satu(p.i, t); return q ? ["col", "colOff", "row", "rowOff"].map((k, i) => +(satu(q.i, k) || { i: 0 }).i / (i % 2 ? 9525 : 1)) : null; }; for (const nm of ["sp", "pic"]) for (const s of el(p.i, nm)) { if (!s.a.macro || /<(?:\w+:)?cNvPr\b[^>]*hidden="1"/.test(s.i)) continue; const a = jg("from") || [1, 0, 1, 0], b = jg("to") || [a[0] + 2, 0, a[2] + 2, 0]; tambah([...el(s.i, "t")].map(t => urai(t.i)).join("") || (satu(s.i, "cNvPr") || { a: {} }).a.name, s.a.macro, [...a, ...b]); } }
      for (const c of el(x, "control")) { const h = H[c.a["r:id"]]; if (!h || h.t !== "control" || L.btn.some(b => b.ax === c.a.name)) continue; const k = satu(c.i, "anchor"), jg = t => { const q = k && satu(k.i, t); return q ? ["col", "colOff", "row", "rowOff"].map((n, i) => +(satu(q.i, n) || { i: 0 }).i / (i % 2 ? 9525 : 1)) : null; }, a = jg("from") || [1, 0, 1, 0], b = jg("to") || [a[0] + 2, 0, a[2] + 2, 0]; tambah(c.a.name, "", [...a, ...b], c.a.name); }
      W.push(L); kode.push((pr && pr.a.codeName) || "");
    }
    if (!W.length) throw new Tolak("Tidak ada lembar kerja di file ini.", "rusak"); const bv = satu(wb, "workbookView"), wp = satu(wb, "workbookPr"); return { buku: { nama: "Book1", lembar: W, aktif: Math.min(W.length - 1, +(bv && bv.a.activeTab) || 0) }, kode, buku1: (wp && wp.a.codeName) || "ThisWorkbook" };
  }

  /* ---------- wadah OLE (vbaProject.bin) ---------- */
  function ole(u) {
    const d = DV(u); if (u.length < 512 || d.getUint32(0, true) !== 0xe011cfd0) throw new Tolak("Bagian makro di file ini rusak.", "rusak"); const S = 1 << d.getUint16(30, true), M = 1 << d.getUint16(32, true), sek = i => u.subarray((i + 1) * S, (i + 2) * S), AKHIR = 0xfffffffa;
    const fl = []; for (let i = 0; i < 109; i++) { const v = d.getUint32(76 + i * 4, true); if (v < AKHIR) fl.push(v); } for (let q = d.getUint32(68, true), n = 0; q < AKHIR && n < 5000; n++) { const s = DV(sek(q)); for (let i = 0; i < S / 4 - 1; i++) { const v = s.getUint32(i * 4, true); if (v < AKHIR) fl.push(v); } q = s.getUint32(S - 4, true); }
    const fat = []; fl.forEach(q => { const s = DV(sek(q)); for (let i = 0; i < S / 4 && i * 4 + 4 <= s.byteLength; i++) fat.push(s.getUint32(i * 4, true)); });
    const rantai = (a, T, ambil, uk) => { const p = []; for (let n = 0; a < AKHIR && n <= T.length; n++) { p.push(ambil(a)); a = T[a]; } const o = new Uint8Array(p.reduce((x, y) => x + y.length, 0)); let i = 0; p.forEach(q => { o.set(q, i); i += q.length; }); return uk === undefined ? o : o.subarray(0, uk); };
    const dir = rantai(d.getUint32(48, true), fat, sek), D = DV(dir), E = []; for (let i = 0; i + 128 <= dir.length; i += 128) { const l = D.getUint16(i + 64, true); E.push({ n: l > 2 ? new TextDecoder("utf-16le").decode(dir.subarray(i, i + l - 2)) : "", t: dir[i + 66], l: D.getUint32(i + 68, true), r: D.getUint32(i + 72, true), c: D.getUint32(i + 76, true), s: D.getUint32(i + 116, true), z: D.getUint32(i + 120, true) }); }
    const mfs = DV(rantai(d.getUint32(60, true), fat, sek)), mf = []; for (let i = 0; i + 4 <= mfs.byteLength; i += 4) mf.push(mfs.getUint32(i, true)); const mini = E[0] ? rantai(E[0].s, fat, sek) : new Uint8Array(0), batas = d.getUint32(56, true);
    const isi = e => e.z < batas ? rantai(e.s, mf, i => mini.subarray(i * M, (i + 1) * M), e.z) : rantai(e.s, fat, sek, e.z);
    const folder = e => { const o = new Map(), sudah = new Set(), ke = i => { if (i >= E.length || sudah.has(i)) return; sudah.add(i); const x = E[i]; ke(x.l); o.set(x.n.toLowerCase(), x.t === 2 ? { n: x.n, get isi() { return isi(x); } } : { n: x.n, folder: folder(x) }); ke(x.r); }; ke(e.c); return o; }; return folder(E[0]);
  }
  /* kompresi MS-OVBA */
  function longgarkan(u) {
    if (u[0] !== 1) throw new Tolak("Bagian makro di file ini tidak bisa dibaca.", "rusak"); const o = []; let p = 1;
    while (p + 2 <= u.length) { const h = u[p] | u[p + 1] << 8, z = Math.min(u.length, p + (h & 0xfff) + 3), aw = o.length; p += 2; if (!(h & 0x8000)) { for (let i = 0; i < 4096 && p < u.length; i++) o.push(u[p++]); continue; }
      while (p < z) { const f = u[p++]; for (let b = 0; b < 8 && p < z; b++) { if (!(f >> b & 1)) { o.push(u[p++]); continue; } const t = u[p] | u[p + 1] << 8; p += 2; const j = o.length - aw; let n = 4; while (1 << n < j) n++; const ms = 0xffff >> n, pj = (t & ms) + 3, mu = (t >> 16 - n) + 1; for (let i = 0; i < pj; i++) o.push(o[o.length - mu]); } } }
    return new Uint8Array(o);
  }

  /* ---------- rancangan UserForm (MS-OFORMS) ---------- */
  const pt = v => Math.round(v / 35.27778 * 4) / 4, warnaOle = v => { v >>>= 0; if (v >>> 24 === 0x80) return { 5: "#ffffff", 13: "#0078d7", 14: "#ffffff", 8: "#000000" }[v & 255]; return "#" + [v & 255, v >> 8 & 255, v >> 16 & 255].map(x => x.toString(16).padStart(2, "0")).join(""); };
  class Baca {
    constructor(u, p) { this.u = u; this.d = DV(u); this.p = p || 0; this.a = this.p; }
    rata(n) { const s = (this.p - this.a) % n; if (s) this.p += n - s; } n1() { return this.d.getUint8(this.p++); } n2() { this.rata(2); this.p += 2; return this.d.getUint16(this.p - 2, true); } n4() { this.rata(4); this.p += 4; return this.d.getUint32(this.p - 4, true); } i4() { return this.n4() | 0; }
    teks(c) { const n = c & 0x7fffffff, s = this.u.subarray(this.p, this.p + n); this.p += n; this.rata(4); return c >>> 31 ? new TextDecoder("windows-1252").decode(s) : new TextDecoder("utf-16le").decode(s); }
  }
  /* membaca kolom berurutan sesuai topeng: [bit, ukuran, nama] */
  const kolom = (b, ada, K) => { const o = {}; for (const [i, uk, n] of K) if (ada(i)) { const v = uk === 1 ? b.n1() : uk === 2 ? b.n2() : b.n4(); if (n) o[n] = v; } b.rata(4); return o; };
  function huruf(u, p, o) { try { const b = new Baca(u, p); if (b.n1() !== 0 || b.n1() !== 2) return; b.n2(); const m = b.n4(), q = kolom(b, i => m >> i & 1, [[0, 4], [1, 4, "ef"], [2, 4, "h"], [4, 1], [5, 1], [6, 1, "al"], [7, 2, "tb"]]); if (q.h) o.fs = Math.round(q.h / 20); if (q.ef & 1 || q.tb >= 700) o.fb = true; if (q.al === 3) o.al = "tengah"; if (q.al === 2) o.al = "kanan"; } catch (e) { /* huruf bawaan */ } }
  function kontrol(jns, u) {
    const o = {}; try {
      const b = new Baca(u); b.n1(); b.n1(); const cb = b.n2(), akhir = b.p + cb, m = b.n4(); b.a = 0; let q;
      if (jns === "Label" || jns === "CommandButton") {
        const L = jns === "Label"; q = kolom(b, i => m >> i & 1, L ? [[0, 4, "fg"], [1, 4, "bg"], [2, 4, "vp"], [3, 4, "cap"], [4, 4], [6, 1], [7, 4], [8, 2], [9, 2], [10, 2], [11, 2], [12, 2]] : [[0, 4, "fg"], [1, 4, "bg"], [2, 4, "vp"], [3, 4, "cap"], [4, 4], [6, 1], [7, 2], [8, 2], [10, 2]]);
        o.cap = q.cap !== undefined ? b.teks(q.cap) : ""; if (m >> 5 & 1) { o.w = pt(b.i4()); o.h = pt(b.i4()); }
      } else {
        const m2 = b.n4(), ada = i => i < 32 ? m >>> i & 1 : m2 >>> i - 32 & 1; q = kolom(b, ada, [[0, 4, "vp"], [1, 4, "bg"], [2, 4, "fg"], [3, 4], [4, 1], [5, 1], [6, 1, "gy"], [7, 1], [9, 2, "pc"], [10, 4], [11, 2], [12, 2], [13, 2], [14, 2], [15, 2], [16, 1], [17, 1], [18, 1], [20, 1], [21, 1], [22, 4, "v"], [23, 4, "cap"], [24, 4], [25, 4], [26, 4], [27, 2], [28, 2], [29, 2], [32, 4]]);
        if (ada(8)) { o.w = pt(b.i4()); o.h = pt(b.i4()); } if (q.v !== undefined) { const t = b.teks(q.v); if (["TextBox", "ComboBox"].includes(jns) && t) o.txt = t; } if (q.cap !== undefined) o.cap = b.teks(q.cap); if (q.pc) o.pc = String.fromCharCode(q.pc); if (q.gy === 7) o.sty = "list";
      }
      if (q.bg !== undefined) { const w = warnaOle(q.bg); if (w) o.bg = w; } if (q.fg !== undefined) { const w = warnaOle(q.fg); if (w && w !== "#000000") o.fg = w; } if (q.vp !== undefined && !(q.vp & 2)) o.en = false; huruf(u, akhir, o);
    } catch (e) { /* sifat yang tidak terbaca memakai bawaan */ } return o;
  }
  const JNS = { 12: "Image", 14: "Frame", 15: "TextBox", 16: "SpinButton", 17: "CommandButton", 18: "TabStrip", 21: "Label", 23: "TextBox", 24: "ListBox", 25: "ComboBox", 26: "CheckBox", 27: "OptionButton", 28: "ToggleButton", 47: "ScrollBar", 57: "MultiPage" };
  function isiForm(dir, dx, dy, K, F) {
    const f = dir.get("f"), oS = dir.get("o"); if (!f) return; const u = f.isi, O = oS ? oS.isi : new Uint8Array(0), b = new Baca(u); b.n1(); b.n1(); const cb = b.n2(), akhir = b.p + cb, m = b.n4(), ada = i => m >>> i & 1; b.a = 0;
    const q = kolom(b, ada, [[1, 4, "bg"], [2, 4, "fg"], [3, 4], [6, 4, "bp"], [7, 1], [8, 1], [9, 1], [13, 4], [15, 2], [16, 1], [17, 1], [18, 4], [19, 4, "cap"], [20, 2], [21, 2], [22, 4], [23, 1], [25, 1], [26, 4], [27, 4]]); if (F && q.bg !== undefined) F.bg = warnaOle(q.bg) || F.bg;
    b.p = akhir; const gambar = () => { b.p += 20; b.p += 4 + b.d.getUint32(b.p, true); }; if (ada(15)) gambar();
    if (ada(20)) { const id = b.d.getUint32(b.p, true); b.p += 16; if (id === 0x0be35203) { b.p += 10; b.p += 1 + b.u[b.p]; } else b.p += 4 + b.d.getUint16(b.p + 2, true); } if (ada(21)) gambar();
    const kelas = []; if (!(q.bp !== undefined && q.bp & 0x8000)) { const n = b.d.getUint16(b.p, true); b.p += 2; for (let i = 0; i < n; i++) { const c = b.d.getUint16(b.p + 2, true); kelas.push(b.p); b.p += 4 + c; } }
    const n = b.d.getUint32(b.p, true); b.p += 8; if (n > 2000) return; const J = [], a0 = b.p; while (J.length < n) { const dl = b.u[b.p++]; let t = b.u[b.p++], k = 1; if (t & 128) { k = t & 127; t = b.u[b.p++]; } if (b.p > u.length) return; for (let i = 0; i < k; i++) J.push(dl); } b.p += (4 - (b.p - a0) % 4) % 4;
    let po = 0; for (let i = 0; i < n && b.p + 8 <= u.length; i++) {
      const c = new Baca(u, b.p); c.n2(); const cs = c.n2(), z = c.p + cs, w = c.n4(), s = kolom(c, j => w >>> j & 1, [[0, 4, "nm"], [1, 4, "tg"], [2, 4, "id"], [3, 4], [4, 4, "bf"], [5, 4, "uk"], [6, 2, "ti"], [7, 2, "kl"], [9, 2], [11, 4, "tip"], [12, 4], [13, 4, "cs"], [14, 4, "rs"]]), o = { n: s.nm !== undefined ? c.teks(s.nm) : "", t: JNS[s.kl] || "Lain" };
      if (s.tg !== undefined) c.teks(s.tg); if (w >>> 8 & 1) { o.x = pt(c.i4()) + dx; o.y = pt(c.i4()) + dy; } else { o.x = dx; o.y = dy; } if (s.tip !== undefined) c.teks(s.tip); if (w >>> 12 & 1) { /* kunci lisensi: jarang dipakai */ } if (s.cs !== undefined) o.sumber = c.teks(s.cs); if (s.rs !== undefined) o.rs = c.teks(s.rs); if (s.bf !== undefined && !(s.bf & 2)) o.vis = false; o.ti = s.ti || 0;
      const uk = s.uk || 0; if (["Frame", "MultiPage"].includes(o.t)) { const sub = dir.get("i" + String(s.id).padStart(2, "0")); o.w = 120; o.h = 80; if (sub && sub.folder) { const G = {}, A = []; ukuranForm(sub.folder, G); if (G.w) { o.w = G.w; o.h = G.h; } o.cap = G.cap || ""; isiForm(sub.folder, o.x, o.y + (o.t === "Frame" ? 6 : 14), A); K.push(o, ...A); } else K.push(o); } else { Object.assign(o, { w: 72, h: 18 }, kontrol(o.t, O.subarray(po, po + uk))); K.push(o); po += uk; } b.p = z;
    }
  }
  function ukuranForm(dir, F) { try { const u = dir.get("f").isi, b = new Baca(u); b.n1(); b.n1(); b.n2(); const m = b.n4(), ada = i => m >>> i & 1; b.a = 0; const q = kolom(b, ada, [[1, 4], [2, 4], [3, 4], [6, 4], [7, 1], [8, 1], [9, 1], [13, 4], [15, 2], [16, 1], [17, 1], [18, 4], [19, 4, "cap"], [20, 2], [21, 2], [22, 4], [23, 1], [25, 1], [26, 4], [27, 4]]); if (ada(10)) { F.w = pt(b.i4()); F.h = pt(b.i4()); } if (ada(11)) b.p += 8; if (ada(12)) b.p += 8; if (q.cap !== undefined) F.cap = b.teks(q.cap); } catch (e) { /* ukuran bawaan */ } }
  function form(dir, nama, cat) {
    const F = { cap: nama, w: 240, h: 180, bg: "#f0f0f0", k: [] }; ukuranForm(dir, F); const vf = dir.get("\u0003vbframe"); if (vf) { const t = new TextDecoder("windows-1252").decode(vf.isi), a = k => (t.match(new RegExp(`^\\s*${k}\\s*=\\s*(.+?)\\s*$`, "mi")) || [])[1], c = a("Caption"); if (c) F.cap = c.replace(/^"|"$/g, "").replace(/""/g, '"'); if (+a("ClientWidth")) { F.w = Math.round(a("ClientWidth") / 20); F.h = Math.round(a("ClientHeight") / 20); } }
    isiForm(dir, 0, 0, F.k, F); const asing = F.k.filter(c => !["Label", "TextBox", "ComboBox", "ListBox", "CommandButton", "CheckBox", "OptionButton", "Frame"].includes(c.t)); if (asing.length) cat.push(`Di ${nama} ada kontrol yang belum dikenal web ini: ${asing.map(c => c.n).join(", ")}.`); F.k = F.k.filter(c => !asing.includes(c)).map(c => { const o = { ...c }; if (["TextBox", "ComboBox", "ListBox"].includes(o.t) && !o.bg) o.bg = "#ffffff"; delete o.ti; delete o.sumber; return o; });
    /* kotak bingkai digambar paling belakang */ F.k.sort((a, b) => (b.t === "Frame") - (a.t === "Frame")); return F;
  }

  /* ---------- proyek VBA ---------- */
  function proyek(u, LK, cat) {
    const R = ole(u), V = R.get("vba"), dir = V && V.folder && V.folder.get("dir"); if (!dir) throw new Tolak("Bagian makro di file ini tidak bisa dibaca.", "rusak"); const d = longgarkan(dir.isi), D = DV(d), M = []; let p = 0, cp = 1252, m = null; const mb = b => { let t; try { t = new TextDecoder(cp === 65001 ? "utf-8" : cp === 10000 ? "macintosh" : "windows-" + cp); } catch (e) { t = new TextDecoder("windows-1252"); } return t.decode(b); }, u16 = b => new TextDecoder("utf-16le").decode(b);
    while (p + 6 <= d.length) { const id = D.getUint16(p, true); let n = D.getUint32(p + 2, true); p += 6; if (id === 9) n = 6; const b = d.subarray(p, p + n); p += n; if (id === 3) cp = b[0] | b[1] << 8; else if (id === 0x19) { m = { n: mb(b), o: 0 }; M.push(m); } else if (!m) continue; else if (id === 0x47) m.n = u16(b); else if (id === 0x1a) m.s = mb(b); else if (id === 0x32) m.s = u16(b); else if (id === 0x31) m.o = b[0] | b[1] << 8 | b[2] << 16 | b[3] << 24; else if (id === 0x21) m.std = true; else if (id === 0x10) break; }
    const mods = [], ps = R.get("project"), pt2 = ps ? mb(ps.isi) : "", dok = new Set([...pt2.matchAll(/^Document=([^/\r\n]+)/gm)].map(x => x[1].toLowerCase())), info = {}; const nm = pt2.match(/^Name="([^"]*)"/m); if (nm) info.nama = nm[1];
    for (const x of M) {
      const s = V.folder.get((x.s || x.n).toLowerCase()); if (!s) continue; let k = ""; try { k = mb(longgarkan(s.isi.subarray(x.o))); } catch (e) { cat.push(`Kode di ${x.n} tidak bisa dibaca.`); } k = k.replace(/\r\n?/g, "\n").split("\n").filter(l => !/^Attribute\s+[\w.]+\s*=/i.test(l)).join("\n").replace(/\s+$/, ""); if (k) k += "\n";
      const fr = R.get(x.n.toLowerCase()), i = LK.kode.findIndex(c => c.toLowerCase() === x.n.toLowerCase());
      if (fr && fr.folder && fr.folder.get("f")) mods.push({ nama: x.n, jenis: "form", kode: k, form: form(fr.folder, x.n, cat) }); else if (i >= 0) mods.push({ nama: x.n, jenis: "sheet", sheet: LK.buku.lembar[i].nama, kode: k }); else if (x.n.toLowerCase() === LK.buku1.toLowerCase()) mods.push({ nama: x.n, jenis: "book", kode: k }); else if (dok.has(x.n.toLowerCase())) continue; else { mods.push({ nama: x.n, jenis: "std", kode: k }); if (!x.std && k) cat.push(`${x.n} adalah Class Module. Web ini membacanya seperti Module biasa.`); }
    }
    const urut = { sheet: 0, book: 1, form: 2, std: 3 }; mods.sort((a, b) => urut[a.jenis] - urut[b.jenis]); return { mods, info };
  }
  function lengkapi(LK, P) { LK.buku.lembar.map((s, i) => [s, i]).reverse().forEach(([s, i]) => { if (P.mods.some(m => m.sheet === s.nama)) return; let n = LK.kode[i] || "Sheet" + (i + 1), k = i + 1; while (P.mods.some(m => m.nama.toLowerCase() === n.toLowerCase())) n = "Sheet" + ++k; P.mods.unshift({ nama: n, jenis: "sheet", sheet: s.nama, kode: "" }); }); if (!P.mods.some(m => m.jenis === "book")) P.mods.splice(LK.buku.lembar.length, 0, { nama: "ThisWorkbook", jenis: "book", kode: "" }); }
  /* tombol ActiveX: kodenya di lembar, biasanya hanya memanggil satu makro */
  function activeX(LK, P, cat) { const mk = new Map(); P.mods.filter(m => m.jenis === "std").forEach(m => { for (const x of m.kode.matchAll(/^[ \t]*(?:public[ \t]+)?sub[ \t]+(\w+)/gim)) mk.set(x[1].toLowerCase(), x[1]); }); LK.buku.lembar.forEach(s => s.btn.forEach(b => { if (!b.ax) return; const m = P.mods.find(m => m.sheet === s.nama), k = m && (m.kode.match(new RegExp(`sub\\s+${b.ax}_Click\\s*\\([^\\n]*\\n([\\s\\S]*?)end\\s+sub`, "i")) || [])[1]; const g = (k || "").match(/\w+/g) || [], n = g.find(w => mk.has(w.toLowerCase())); if (n) b.mac = mk.get(n.toLowerCase()); else cat.push(`Tombol ${b.ax} di lembar ${s.nama} belum memanggil makro di Module.`); })); }

  /* ---------- pintu masuk ---------- */
  async function buka(data, nama) {
    const u = U8(data), cat = [], akh = ((nama || "").match(/\.(\w+)$/) || [])[1]; if (!u.length) throw new Tolak("File ini kosong.", "rusak"); if (u.length > 2e7) throw new Tolak("File ini terlalu besar. Batasnya 20 MB.", "besar");
    if (u[0] === 0xd0 && u[1] === 0xcf) { let R = null; try { R = ole(u); } catch (e) { R = null; } if (R && R.get("encryptedpackage")) throw new Tolak("File ini diberi password untuk membukanya. Hapus dulu password-nya di Excel (File → Info → Protect Workbook → Encrypt with Password, lalu kosongkan), simpan, lalu kirim lagi.", "sandi"); throw new Tolak("Ini file Excel model lama (.xls). Di Excel klik File → Save As, pilih <b>Excel Macro-Enabled Workbook (*.xlsm)</b>, lalu kirim file yang baru.", "lama"); }
    if (u[0] !== 0x50 || u[1] !== 0x4b) throw new Tolak(`File ini bukan file Excel${akh ? ` (.${akh})` : ""}. Kirim file yang berakhiran <b>.xlsm</b>.`, "bukan"); const z = zip(u); if (z.nama.includes("xl/workbook.bin")) throw new Tolak("Ini file .xlsb. Di Excel klik File → Save As, pilih <b>Excel Macro-Enabled Workbook (*.xlsm)</b>, lalu kirim file yang baru.", "xlsb"); if (!z.nama.includes("xl/workbook.xml")) throw new Tolak("File ini bukan file Excel. Kirim file yang berakhiran <b>.xlsm</b>.", "bukan");
    const LK = await lembarKerja(z, cat), v = await z.ambil("xl/vbaProject.bin"); if (!v) throw new Tolak(akh === "xlsm" ? "File ini belum berisi makro sama sekali. Tulis dulu makronya di Visual Basic (Alt+F11), simpan, lalu kirim lagi." : "File ini <b>.xlsx</b>, jadi makronya tidak ikut tersimpan. Di Excel klik File → Save As, pilih <b>Excel Macro-Enabled Workbook (*.xlsm)</b>, lalu kirim file yang baru. Lakukan sebelum Excel ditutup, supaya kodemu tidak hilang.", "tanpa");
    const P = proyek(v, LK, cat); lengkapi(LK, P); activeX(LK, P, cat); LK.buku.lembar.forEach(s => s.btn.forEach(b => { b.mac = b.mac.replace(/^\w+\.(?=\w)/, ""); })); try { B.hitung(LK.buku); } catch (e) { /* rumus yang tidak dikenal dibiarkan */ } LK.buku.nama = (nama || "Book1").replace(/\.\w+$/, ""); return { buku: LK.buku, proyek: P, dev: true, file: null, tab: "Developer", catatan: cat };
  }
  return { buka, Tolak, longgarkan, ole, zip };
})();
if (typeof module !== "undefined") module.exports = BERKAS;

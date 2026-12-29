/* Buku kerja: sel, rumus, tampilan angka, ujung data (Ctrl+panah). */
var BUKU = (function () {
  "use strict";
  const V = typeof VBA !== "undefined" ? VBA : require("./vba.js");
  const MAXR = 1048576, MAXC = 16384;
  const kolom = n => { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
  const nomor = s => { let n = 0; for (const c of s.toUpperCase()) n = n * 26 + c.charCodeAt(0) - 64; return n; };
  const alamat = (r, c, abs) => abs ? `$${kolom(c)}$${r}` : kolom(c) + r;
  function alamatRange(a, abs) { const A = alamat(a.r1, a.c1, abs); if (a.r1 === 1 && a.r2 === MAXR) return abs ? `$${kolom(a.c1)}:$${kolom(a.c2)}` : `${kolom(a.c1)}:${kolom(a.c2)}`; if (a.c1 === 1 && a.c2 === MAXC) return abs ? `$${a.r1}:$${a.r2}` : `${a.r1}:${a.r2}`; return a.r1 === a.r2 && a.c1 === a.c2 ? A : A + ":" + alamat(a.r2, a.c2, abs); }
  function bacaRange(t) {
    let s = null, m; t = String(t).trim(); if ((m = t.match(/^(?:'([^']+)'|([A-Za-z0-9_ ]+))!(.+)$/))) { s = m[1] || m[2]; t = m[3]; } t = t.replace(/\$/g, "");
    const satu = x => { const q = x.match(/^([A-Za-z]{1,3})(\d+)$/); if (!q) return null; const c = nomor(q[1]), r = +q[2]; return r < 1 || r > MAXR || c > MAXC ? null : [r, c]; };
    if ((m = t.match(/^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/))) { const a = nomor(m[1]), b = nomor(m[2]); return { s, r1: 1, r2: MAXR, c1: Math.min(a, b), c2: Math.max(a, b) }; }
    if ((m = t.match(/^(\d+):(\d+)$/))) { const a = +m[1], b = +m[2]; if (a < 1 || b < 1) return null; return { s, r1: Math.min(a, b), r2: Math.max(a, b), c1: 1, c2: MAXC }; }
    const p = t.split(":"); if (p.length > 2) return null; const a = satu(p[0]), b = p[1] ? satu(p[1]) : a; if (!a || !b) return null;
    return { s, r1: Math.min(a[0], b[0]), c1: Math.min(a[1], b[1]), r2: Math.max(a[0], b[0]), c2: Math.max(a[1], b[1]) };
  }
  const K = (r, c) => r + "," + c;
  const lembar = nama => ({ nama, sel: {}, lebar: {}, btn: [], pil: { r1: 1, c1: 1, r2: 1, c2: 1, r: 1, c: 1 } });
  const baru = (nama, sheets) => ({ nama: nama || "Book1", lembar: (sheets || ["Sheet1"]).map(lembar), aktif: 0 });
  const cel = (s, r, c) => s.sel[K(r, c)];
  const kosong = s => s === undefined || ((s.v === undefined || s.v === null || s.v === "") && !s.f);
  const isTgl = nf => !!nf && /[dyh]|mm/i.test(nf) && !/[#0]/.test(nf);
  function nilai(s, r, c) { const x = cel(s, r, c); return x ? (x.v === null ? undefined : x.v) : undefined; }
  function buatSel(s, r, c) { const k = K(r, c); return s.sel[k] || (s.sel[k] = {}); }
  function rapih(s, r, c) { const k = K(r, c), x = s.sel[k]; if (x && kosong(x) && (!x.g || !Object.keys(x.g).length)) delete s.sel[k]; }
  function gaya(s, r, c, g) { const x = buatSel(s, r, c); x.g = Object.assign({}, x.g, g); for (const k in x.g) if (x.g[k] === null || x.g[k] === undefined || x.g[k] === false) delete x.g[k]; rapih(s, r, c); }
  /* mengisi dari VBA atau dari ketikan (keduanya: teks angka jadi angka) */
  function isi(s, r, c, v) {
    const x = buatSel(s, r, c); delete x.f; delete x.t;
    if (v === undefined || v === null || v === "") { x.v = undefined; rapih(s, r, c); return; }
    if (v instanceof V.VDate) { x.v = v.n; if (!x.g || !isTgl(x.g.nf)) x.g = Object.assign({}, x.g, { nf: v.n < 1 && v.n > 0 ? "hh:mm:ss" : v.n % 1 ? "dd/mm/yyyy hh:mm" : "dd/mm/yyyy" }); return; }
    if (typeof v === "string") {
      if (x.g && x.g.nf === "@") { x.v = v; return; }
      if (v[0] === "=" && v.length > 1) { x.f = v; x.v = undefined; return; }
      if (v[0] === "'") { x.v = v.slice(1); x.t = 1; return; }
      const a = V.angkaTeks(v); if (a !== null) { x.v = a; if (/,/.test(v) && !(x.g && x.g.nf)) x.g = Object.assign({}, x.g, { nf: "#,##0" }); return; }
      if (/^-?\d+(\.\d+)?%$/.test(v)) { x.v = parseFloat(v) / 100; if (!(x.g && x.g.nf)) x.g = Object.assign({}, x.g, { nf: "0%" }); return; }
      if (/^true$/i.test(v)) { x.v = true; return; } if (/^false$/i.test(v)) { x.v = false; return; }
      const d = /\d/.test(v) ? V.bacaTanggal(v) : null; if (d !== null) { x.v = d; if (!x.g || !isTgl(x.g.nf)) x.g = Object.assign({}, x.g, { nf: d < 1 ? (/:\d+:/.test(v) ? "hh:mm:ss" : "hh:mm") : d % 1 ? "dd/mm/yyyy hh:mm" : "dd/mm/yyyy" }); return; }
    }
    x.v = v;
  }
  function tampil(x) {
    if (!x) return ""; const v = x.v; if (v === undefined || v === null) return x.f ? "0" : ""; if (v && v.galat) return v.galat; if (v === true) return "TRUE"; if (v === false) return "FALSE"; if (typeof v === "string") return v;
    const nf = x.g && x.g.nf; if (nf && nf !== "General") return V.format(isTgl(nf) ? new V.VDate(v) : v, nf);
    const s = V.str(v); return Math.abs(v) >= 1e11 ? v.toExponential(5).replace(/\.?0+e/, "E").replace("e", "E").replace(/E\+(\d)$/, "E+0$1") : s;
  }
  const teksEdit = x => !x ? "" : x.f ? x.f : typeof x.v === "number" && x.g && isTgl(x.g.nf) ? V.teksTanggal(x.v) : typeof x.v === "string" ? (x.t ? "'" : "") + x.v : tampil({ v: x.v });

  /* ---------- rumus ---------- */
  const G = g => ({ galat: g });
  const rata = a => { const o = []; for (const x of a) { if (x && x.rng) { for (const v of x.isi()) o.push({ v, r: 1 }); } else o.push({ v: x }); } return o; };
  const angka2 = a => { const o = []; for (const { v, r } of rata(a)) { if (v && v.galat) throw v; if (typeof v === "number") o.push(v); else if (!r && v !== undefined && v !== "") { const n = V.angkaTeks(String(v)); if (n === null) throw G("#VALUE!"); o.push(n); } } return o; };
  function cocok(kr) { const m = String(kr === undefined ? "" : typeof kr === "number" ? kr : kr).match(/^(<>|<=|>=|=|<|>)?(.*)$/s), o = m[1] || "=", n = V.angkaTeks(m[2]); return v => { if (n !== null) { const a = typeof v === "number" ? v : null; if (a === null) return o === "<>"; return o === "=" ? a === n : o === "<>" ? a !== n : o === "<" ? a < n : o === ">" ? a > n : o === "<=" ? a <= n : a >= n; } const a = String(v === undefined ? "" : v).toLowerCase(), b = m[2].toLowerCase(); const sama = /[*?]/.test(b) ? new RegExp("^" + b.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, ".") + "$").test(a) : a === b; return o === "<>" ? !sama : sama; }; }
  const sama = (a, b) => typeof a === "string" && typeof b === "string" ? a.toLowerCase() === b.toLowerCase() : a === b;
  const FN = {
    SUM: a => angka2(a).reduce((x, y) => x + y, 0), AVERAGE: a => { const n = angka2(a); if (!n.length) throw G("#DIV/0!"); return n.reduce((x, y) => x + y, 0) / n.length; }, MAX: a => { const n = angka2(a); return n.length ? Math.max(...n) : 0; }, MIN: a => { const n = angka2(a); return n.length ? Math.min(...n) : 0; }, COUNT: a => rata(a).filter(x => typeof x.v === "number").length, COUNTA: a => rata(a).filter(x => x.v !== undefined && x.v !== "").length,
    COUNTIF: a => { const f = cocok(a[1]); return a[0].isi().filter(f).length; }, SUMIF: a => { const f = cocok(a[1]), q = a[0].isi(), w = (a[2] || a[0]); const o = a[2] ? w.isi() : q; let t = 0; q.forEach((v, i) => { if (f(v) && typeof o[i] === "number") t += o[i]; }); return t; },
    ABS: a => Math.abs(a[0]), ROUND: a => { const p = 10 ** (a[1] || 0); return Math.sign(a[0]) * Math.round(Math.abs(a[0]) * p + 1e-9) / p; }, INT: a => Math.floor(a[0]), MOD: a => a[0] - a[1] * Math.floor(a[0] / a[1]), AND: a => rata(a).every(x => !!x.v), OR: a => rata(a).some(x => !!x.v), NOT: a => !a[0],
    LEN: a => V.str(a[0]).length, LEFT: a => V.str(a[0]).slice(0, a[1] === undefined ? 1 : a[1]), RIGHT: a => V.str(a[0]).slice(-(a[1] === undefined ? 1 : a[1])), MID: a => V.str(a[0]).substr(a[1] - 1, a[2]), UPPER: a => V.str(a[0]).toUpperCase(), LOWER: a => V.str(a[0]).toLowerCase(), TRIM: a => V.str(a[0]).trim().replace(/ +/g, " "), CONCATENATE: a => a.map(V.str).join(""), TODAY: () => Math.floor(V.sekarang()), NOW: () => V.sekarang(), TEXT: a => V.format(a[0], V.str(a[1])),
    MATCH: a => { const i = a[1].isi().findIndex(v => sama(v, a[0])); if (i < 0) throw G("#N/A"); return i + 1; },
    VLOOKUP: a => { const t = a[1], n = t.r2 - t.r1 + 1, dekat = a[3] === undefined || a[3] === true || (typeof a[3] === "number" && a[3] !== 0); let h = -1; for (let i = 0; i < Math.min(n, 5000); i++) { const v = t.at(i, 0); if (dekat ? typeof v === typeof a[0] && v <= a[0] : sama(v, a[0])) { h = i; if (!dekat) break; } } if (h < 0) throw G("#N/A"); if (a[2] > t.c2 - t.c1 + 1) throw G("#REF!"); const v = t.at(h, a[2] - 1); return v === undefined ? 0 : v; }
  };
  function acuan(b, s, a, ambil) { return { rng: true, ...a, lembar: s, at: (i, j) => ambil(s, a.r1 + i, a.c1 + j), isi() { const o = []; let mr = a.r2, mc = a.c2; if (mr - a.r1 > 5000 || mc - a.c1 > 100) { mr = a.r1; mc = a.c1; for (const k in s.sel) { const [r, c] = k.split(",").map(Number); if (r > mr) mr = r; if (c > mc) mc = c; } mr = Math.min(mr, a.r2); mc = Math.min(mc, a.c2); } for (let r = a.r1; r <= mr; r++) for (let c = a.c1; c <= mc; c++) o.push(ambil(s, r, c)); return o; } }; }
  function rumus(b, s, f, ambil) {
    const T = []; let m, r = f.slice(1); const re = /\s*(?:("(?:[^"]|"")*")|((?:'[^']+'|[A-Za-z_][A-Za-z0-9_ ]*?)!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3})(?![A-Za-z0-9_(])|(\d+\.?\d*(?:[eE][-+]?\d+)?|\.\d+)|([A-Za-z][A-Za-z0-9.]*)|(<>|<=|>=|[-+*\/^&=<>(),;%]))/y; let p = 0;
    while (p < r.length) { if (/^\s*$/.test(r.slice(p))) break; re.lastIndex = p; m = re.exec(r); if (!m) throw G("#NAME?"); T.push(m[1] ? { t: "s", v: m[1].slice(1, -1).replace(/""/g, '"') } : m[3] ? { t: "r", s: m[2], v: m[3] } : m[4] ? { t: "n", v: +m[4] } : m[5] ? { t: "f", v: m[5].toUpperCase() } : { t: "o", v: m[6] === ";" ? "," : m[6] }); p = re.lastIndex; }
    let i = 0; const n = () => T[i] || {}, op = v => n().t === "o" && n().v === v && (i++, true);
    const satu = x => { if (x && x.rng) { x = x.at(0, 0); } if (x && x.galat) throw x; return x; }, N = x => { x = satu(x); if (x === undefined || x === "") { if (x === "") throw G("#VALUE!"); return 0; } if (typeof x === "boolean") return x ? 1 : 0; if (typeof x === "string") { const a = V.angkaTeks(x); if (a === null) throw G("#VALUE!"); return a; } return x; };
    const cmp = () => { let a = cat(); while (n().t === "o" && ["=", "<>", "<", ">", "<=", ">="].includes(n().v)) { const o = n().v; i++; let x = satu(a), y = satu(cat()); if (x === undefined) x = typeof y === "string" ? "" : 0; if (y === undefined) y = typeof x === "string" ? "" : 0; const eq = sama(x, y); if (o === "=") a = eq; else if (o === "<>") a = !eq; else { const lt = typeof x === typeof y ? (typeof x === "string" ? x.toLowerCase() < y.toLowerCase() : x < y) : typeof x === "number"; a = o === "<" ? lt && !eq : o === ">" ? !lt && !eq : o === "<=" ? lt || eq : !lt || eq; } } return a; };
    const cat = () => { let a = add(); while (op("&")) a = V.str(satu(a)) + V.str(satu(add())); return a; };
    const add = () => { let a = mul(); for (;;) { if (op("+")) a = N(a) + N(mul()); else if (op("-")) a = N(a) - N(mul()); else return a; } };
    const mul = () => { let a = neg(); for (;;) { if (op("*")) a = N(a) * N(neg()); else if (op("/")) { const d = N(neg()); if (!d) throw G("#DIV/0!"); a = N(a) / d; } else return a; } };
    const neg = () => op("-") ? -N(neg()) : op("+") ? neg() : pow(); const pow = () => { let a = pct(); while (op("^")) a = N(a) ** N(pct()); return a; }; const pct = () => { let a = prim(); while (op("%")) a = N(a) / 100; return a; };
    const prim = () => {
      const x = n(); i++;
      if (x.t === "n" || x.t === "s") return x.v;
      if (x.t === "r") { let sh = s; if (x.s) { const nm = x.s.slice(0, -1).replace(/^'|'$/g, "").toLowerCase(); sh = b.lembar.find(q => q.nama.toLowerCase() === nm); if (!sh) throw G("#REF!"); } return acuan(b, sh, bacaRange(x.v), ambil); }
      if (x.t === "o" && x.v === "(") { const a = cmp(); if (!op(")")) throw G("#NAME?"); return a; }
      if (x.t === "f") {
        if (x.v === "TRUE") return true; if (x.v === "FALSE") return false; if (!op("(")) throw G("#NAME?");
        const a = []; const lewati = () => { let d = 0; while (i < T.length) { const y = n(); if (y.t === "o") { if (y.v === "(") d++; if (y.v === ")") { if (!d) return; d--; } if (y.v === "," && !d) return; } i++; } };
        if (x.v === "IF" || x.v === "IFERROR") { const i0 = i; let k, val; if (x.v === "IF") { k = satu(cmp()); k = typeof k === "string" ? false : !!k; let o; if (op(",")) { if (k) { o = satu(cmp()); if (op(",")) lewati(); } else { lewati(); o = op(",") ? satu(cmp()) : false; } } if (!op(")")) throw G("#NAME?"); return o === undefined ? 0 : o; } try { val = satu(cmp()); if (op(",")) lewati(); } catch (e) { if (!e.galat) throw e; i = i0; lewati(); val = op(",") ? satu(cmp()) : 0; } if (!op(")")) throw G("#NAME?"); return val === undefined ? 0 : val; }
        while (!op(")")) { if (i >= T.length) throw G("#NAME?"); a.push(n().t === "o" && n().v === "," ? undefined : cmp()); if (!op(",")) { if (!op(")")) throw G("#NAME?"); break; } }
        const F = FN[x.v]; if (!F) throw G("#NAME?"); const mentah = ["SUM", "AVERAGE", "MAX", "MIN", "COUNT", "COUNTA", "AND", "OR"].includes(x.v), pos = { COUNTIF: [0], SUMIF: [0, 2], VLOOKUP: [1], MATCH: [1] }[x.v] || [];
        return F(mentah ? a : a.map((q, j) => pos.includes(j) ? q : satu(q)));
      }
      throw G("#NAME?");
    };
    const h = satu(cmp()); if (i < T.length) throw G("#NAME?"); return h === undefined ? 0 : h;
  }
  function hitung(b) {
    const jalan = new Set(), sudah = new Set();
    const ambil = (s, r, c) => { const x = cel(s, r, c); if (!x) return undefined; if (x.f) { const k = s.nama + "!" + r + "," + c; if (!sudah.has(k)) { if (jalan.has(k)) return 0; jalan.add(k); try { x.v = rumus(b, s, x.f, ambil); } catch (e) { if (!e || !e.galat) throw e; x.v = e; } jalan.delete(k); sudah.add(k); } } if (x.v && x.v.galat) throw x.v; return x.v === null ? undefined : x.v; };
    for (const s of b.lembar) for (const k in s.sel) if (s.sel[k].f) { const [r, c] = k.split(",").map(Number); try { ambil(s, r, c); } catch (e) { if (!e || !e.galat) throw e; } }
  }
  const geser = (f, dr, dc) => f.replace(/("[^"]*")|(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\w(])/g, (w, q, a, c, d, r) => q ? q : a + (a ? c.toUpperCase() : kolom(Math.max(1, nomor(c) + dc))) + d + (d ? r : Math.max(1, +r + dr)));
  const keR1C1 = (f, r0, c0) => f[0] !== "=" ? f : f.replace(/("[^"]*")|(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\w(])/g, (w, q, a, c, d, r) => { if (q) return q; const dr = +r - r0, dc = nomor(c) - c0; return "R" + (d ? r : dr ? `[${dr}]` : "") + "C" + (a ? nomor(c) : dc ? `[${dc}]` : ""); });
  const dariR1C1 = (f, r0, c0) => f[0] !== "=" ? f : f.replace(/("[^"]*")|\bR(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?(?![\w(])/g, (w, q, a, b) => { if (q) return q; const r = !a ? r0 : a[0] === "[" ? r0 + +a.slice(1, -1) : "$" + a, c = !b ? kolom(c0) : b[0] === "[" ? kolom(c0 + +b.slice(1, -1)) : "$" + kolom(+b); return c + r; });

  /* Ctrl+panah */
  function ujung(s, r, c, arah) {
    const dr = arah === "bawah" ? 1 : arah === "atas" ? -1 : 0, dc = arah === "kanan" ? 1 : arah === "kiri" ? -1 : 0;
    const ada = (a, b) => a >= 1 && b >= 1 && a <= MAXR && b <= MAXC && !kosong(cel(s, a, b));
    let y = r + dr, x = c + dc; const bts = () => [dr > 0 ? MAXR : dr < 0 ? 1 : r, dc > 0 ? MAXC : dc < 0 ? 1 : c];
    if (y < 1 || x < 1 || y > MAXR || x > MAXC) return [r, c];
    if (ada(r, c) && ada(y, x)) { while (ada(y + dr, x + dc)) { y += dr; x += dc; } return [y, x]; }
    let best = null; for (const k in s.sel) { if (kosong(s.sel[k])) continue; const [a, b] = k.split(",").map(Number); if (dr) { if (b !== c || (a - r) * dr <= 0) continue; if (!best || (a - best[0]) * dr < 0) best = [a, b]; } else { if (a !== r || (b - c) * dc <= 0) continue; if (!best || (b - best[1]) * dc < 0) best = [a, b]; } }
    return best || bts();
  }
  function batas(s) { let r = 1, c = 1; for (const k in s.sel) { const [a, b] = k.split(",").map(Number); if (a > r) r = a; if (b > c) c = b; } return { r, c }; }
  function daerah(s, r, c) { let a = { r1: r, c1: c, r2: r, c2: c }, u = true; const ada = (y, x) => y >= 1 && x >= 1 && !kosong(cel(s, y, x)); while (u) { u = false; for (let x = a.c1 - 1; x <= a.c2 + 1; x++) { if (ada(a.r1 - 1, x)) { a.r1--; u = true; } if (ada(a.r2 + 1, x)) { a.r2++; u = true; } } for (let y = a.r1 - 1; y <= a.r2 + 1; y++) { if (ada(y, a.c1 - 1)) { a.c1--; u = true; } if (ada(y, a.c2 + 1)) { a.c2++; u = true; } } } return a; }
  function hapusBaris(s, r1, r2, c1, c2) { const n = r2 - r1 + 1, o = {}; for (const k in s.sel) { const [r, c] = k.split(",").map(Number); if (c < c1 || c > c2 || r < r1) o[k] = s.sel[k]; else if (r > r2) o[K(r - n, c)] = s.sel[k]; } s.sel = o; }
  function sisipBaris(s, r1, r2, c1, c2) { const n = r2 - r1 + 1, o = {}; for (const k in s.sel) { const [r, c] = k.split(",").map(Number); if (c < c1 || c > c2 || r < r1) o[k] = s.sel[k]; else o[K(r + n, c)] = s.sel[k]; } s.sel = o; }
  const klon = o => JSON.parse(JSON.stringify(o));
  return { MAXR, MAXC, K, kolom, nomor, alamat, alamatRange, bacaRange, lembar, baru, cel, kosong, isTgl, nilai, isi, gaya, tampil, teksEdit, hitung, FN, acuan, geser, keR1C1, dariR1C1, ujung, batas, daerah, hapusBaris, sisipBaris, klon };
})();
if (typeof module !== "undefined") module.exports = BUKU;

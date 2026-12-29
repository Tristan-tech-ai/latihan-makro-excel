/* Penguji: menjalankan makro buatan siswa di salinan buku kerja, dengan isian dan klik yang sudah ditentukan. */
var UJI = (function () {
  "use strict";
  const B = typeof BUKU !== "undefined" ? BUKU : require("./buku.js"), V = typeof VBA !== "undefined" ? VBA : require("./vba.js"), J = typeof JALAN !== "undefined" ? JALAN : require("./jalan.js");
  let BATAS = 400000;
  class F {
    constructor(u, f) { this.u = u; this.f = f; this.nama = f.nama; }
    get buka() { return this.f.buka && !this.f.bekas; }
    cari(nm, jenis, ke) { const N = [].concat(nm).map(x => x.toLowerCase()), K = this.f.k; let c = K.find(c => N.includes(c.nl)); if (c) return c; if (jenis) { const s = K.filter(c => c.t === jenis); if (jenis === "CommandButton") { c = s.find(c => N.some(n => c.cap.toLowerCase().includes(n.replace(/^cmd/, "")))); if (c) return c; } else if (ke !== undefined) { const u = s.slice().sort((a, b) => a.d.y - b.d.y || a.d.x - b.d.x); if (u[ke]) return u[ke]; } } throw new Error(`Di form belum ada kontrol bernama ${[].concat(nm)[0]}.`); }
    async isi(nm, v, jenis, ke) { const c = this.cari(nm, jenis || (/^cbo/i.test([].concat(nm)[0]) ? "ComboBox" : "TextBox"), ke), M = this.u.m; if (c.sty === "list" && !c.items.includes(String(v))) throw new Error(`Pilihan "${v}" tidak ada di ${c.n}.`); await M.acara(this.f, c.n, "Enter"); await M.putar(M.ganti(c, String(v))); await M.acara(this.f, c.n, "AfterUpdate"); await M.acara(this.f, c.n, "Exit", [{ v: false, ktk: { v: false, ty: "V" } }]); }
    async klik(nm) { if (!this.buka) throw new Error("Form sudah tertutup sebelum tombolnya diklik."); await this.u.m.acara(this.f, this.cari(nm, "CommandButton").n, "Click"); }
    nilai(nm, jenis, ke) { const c = this.cari(nm, jenis || (/^cbo/i.test([].concat(nm)[0]) ? "ComboBox" : /^lbl/i.test([].concat(nm)[0]) ? "Label" : "TextBox"), ke); return V.str(c.t === "Label" ? c.cap : c.v); }
    daftar(nm, ke) { return this.cari(nm, "ComboBox", ke).items.slice(); }
  }
  class Uji {
    constructor(st) {
      this.buku = B.klon(st.buku); this.proyek = B.klon(st.proyek); this.pesan = []; this.tanya = []; this.input = []; this.jawab = []; const U = this;
      this.m = new J.Mesin({ buku: this.buku, proyek: this.proyek, awas: BATAS, host: {
        pesan: async (t, b) => { U.pesan.push(t); if (U.jawab.length) return U.jawab.shift(); return (b & 7) === 4 || (b & 7) === 3 ? 6 : 1; }, input: async (t, j, d) => { U.tanya.push(t); return U.input.length ? U.input.shift() : d || null; },
        form: f => new Promise((ok, gagal) => { U.lepas = U.lepas || new Map(); U.lepas.set(f, ok); Promise.resolve().then(async () => { try { if (U.skrip) await U.skrip(new F(U, f)); } catch (e) { gagal(e); return; } if (f.buka) { f.buka = false; f.bekas = true; } ok(); }); }), tutupForm: () => { }, segar() { }, fokus() { }, ubah() { }, cetak() { }
      } });
    }
    ada(n) { return this.m.makro().some(x => x.n.toLowerCase() === n.toLowerCase()); }
    adaForm(n) { return this.proyek.mods.find(m => m.jenis === "form" && (!n || m.nama.toLowerCase() === n.toLowerCase())); }
    lembar(n) { const s = this.buku.lembar.find(s => s.nama.toLowerCase() === n.toLowerCase()); if (!s) throw new Error(`Lembar "${n}" tidak ada.`); return s; }
    q(a) { const q = B.bacaRange(a); return [q.s ? this.lembar(q.s) : this.buku.lembar[0], q]; }
    isi(a, v) { const [s, q] = this.q(a); for (let r = q.r1; r <= q.r2; r++) for (let c = q.c1; c <= q.c2; c++) B.isi(s, r, c, v); B.hitung(this.buku); return this; }
    sel(a) { const [s, q] = this.q(a); return B.nilai(s, q.r1, q.c1); }
    teks(a) { const [s, q] = this.q(a); return B.tampil(B.cel(s, q.r1, q.c1)); }
    kosong(a) { const v = this.sel(a); return v === undefined || v === ""; }
    pilih(a) { const [s, q] = this.q(a); this.buku.aktif = this.buku.lembar.indexOf(s); s.pil = { r1: q.r1, c1: q.c1, r2: q.r1, c2: q.c1, r: q.r1, c: q.c1 }; return this; }
    async jalan(n, o = {}) { this.input = (o.input || []).slice(); this.jawab = (o.jawab || []).slice(); this.pesan = []; this.tanya = []; this.skrip = o.form; this.m.dalam = 0; this.err = null; try { if (o.bukaForm) await this.m.putar(this.m.tampil(this.m.inst(this.m.mod(n)))); else await this.m.jalankan(n); return true; } catch (e) { if (e.kind === "stop") return true; this.err = e; return false; } }
    get galat() { const e = this.err; if (!e) return ""; if (e.lama) return "Makro berputar terus dan tidak selesai."; if (e.kind === "compile") return `Kode belum bisa dijalankan: ${e.message} (baris ${e.l}).`; if (e.no === 1004 && /^Cannot run/.test(e.message)) return `Belum ada makro bernama ${(e.message.match(/'([^']+)'/) || [])[1]}.`; if (e.kind === "run") return `Muncul error ${e.no} (${e.message})${e.pos ? ` di baris ${e.pos.l}` : ""}.`; return e.message; }
  }
  /* mencari sebab yang paling sering pada kode pemula, untuk ditampilkan kalau hasilnya belum benar */
  function diagnosa(st, kunci) {
    const o = [], K = (kunci || []).map(m => m.kode || "").join("\n"), C = s => `<code>${String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")}</code>`, tambah = t => { if (o.length < 3 && !o.includes(t)) o.push(t); };
    const kontrol = new Set(); st.proyek.mods.forEach(m => m.form && m.form.k.forEach(c => kontrol.add(c.n.toLowerCase())));
    for (const m of st.proyek.mods) {
      if (!(m.kode || "").trim()) continue; let M; try { M = V.parse(m.kode); } catch (e) { if (e.kind === "compile") continue; throw e; }
      const umum = new Set(M.vars.flatMap(s => s.k === "const" ? [s.n] : s.d.map(d => d.n)));
      for (const p of M.daftar) {
        const isi = new Set([...umum, ...p.par.map(q => q.n), p.n]), baca = [], masuk = new Set(), banding = [], kiri = [], alamat = x => /^[a-z]{1,2}\d{1,5}$/i.test(x);
        const E = x => { if (!x || typeof x !== "object") return; if (x.k === "id") { baca.push(x); return; } if (x.k === "call") { if (x.f.k !== "id") E(x.f); else { if (x.f.n === "range" && x.a.some(q => q.v && q.v.k === "id" && alamat(q.v.nama) && !isi.has(q.v.n))) { x.a.forEach(q => { if (q.v && q.v.k === "id" && alamat(q.v.nama)) tambah(`Alamat sel di dalam Range harus diapit petik: ${C(`Range("${q.v.nama.toUpperCase()}")`)}.`); }); return; } } x.a.forEach(q => E(q.v)); return; } if (x.k === "mem") { E(x.o); return; } if (x.k === "bin") { if (["=", "<>"].includes(x.op)) banding.push(x); E(x.a); E(x.b); return; } E(x.a); };
        const S = b => (b || []).forEach(s => {
          if (s.k === "let") { if (s.a.k === "id") { if (alamat(s.a.nama) && !isi.has(s.a.n) && !kontrol.has(s.a.n)) { const v = s.v.k === "num" ? s.v.v : s.v.k === "str" ? `"${s.v.v}"` : s.v.k === "id" ? `"${s.v.nama}"` : "..."; kiri.push([s.a.nama.toUpperCase(), v]); } isi.add(s.a.n); if (s.v.k === "call" && s.v.f.k === "id" && s.v.f.n === "inputbox") masuk.add(s.a.n); } else E(s.a); E(s.v); }
          else if (s.k === "set") { if (s.a.k === "id") isi.add(s.a.n); E(s.v); } else if (s.k === "dim" || s.k === "redim") s.d.forEach(d => isi.add(d.n)); else if (s.k === "const") isi.add(s.n); else if (s.k === "do") { if (s.f.k !== "id") E(s.f); s.a.forEach(q => E(q.v)); }
          else { if (s.k === "for" || s.k === "each") isi.add(s.v); ["c", "a", "z", "st", "c1", "c2", "o", "v"].forEach(q => s[q] && typeof s[q] === "object" && !Array.isArray(s[q]) && E(s[q])); if (s.k === "each") E(s.e); }
          if (Array.isArray(s.b)) S(s.b); (s.cs || []).forEach(c => { if (Array.isArray(c.c)) c.c.forEach(q => { E(q.a); E(q.b); }); else E(c.c); S(c.b); }); if (Array.isArray(s.e)) S(s.e);
        });
        S(p.isi);
        if (kiri.length) tambah(`${kiri.map(q => C(q[0])).join(", ")} di sini dianggap <b>nama variabel</b>, bukan sel. Untuk mengisi sel, tulis lengkap. Contohnya ${C(`Range("${kiri[0][0]}").Value = ${kiri[0][1]}`)}.`);
        const kenal = n => isi.has(n) || kontrol.has(n) || n in J.KONST || J.FUNGSI.has(n) || J.OBJEK.has(n) || st.proyek.mods.some(q => q.nama.toLowerCase() === n || new RegExp("\\b(sub|function)\\s+" + n + "\\b", "i").test(q.kode || ""));
        const beda = (a, b) => { if (Math.abs(a.length - b.length) > 1 || a.length < 3) return 9; const d = [...Array(a.length + 1)].map((_, i) => [i]); for (let j = 1; j <= b.length; j++) d[0][j] = j; for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) { d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) d[i][j] = Math.min(d[i][j], d[i - 2][j - 2] + 1); } return d[a.length][b.length]; };
        for (const x of baca) if (!kenal(x.n)) { const mirip = [...isi, ...kontrol].find(n => beda(n, x.n) === 1); tambah(mirip && !new RegExp(`"${x.nama}"`, "i").test(K) ? `${C(x.nama)} belum pernah diisi. Mungkin maksudnya ${C(mirip)}? Cek ejaannya.` : alamat(x.nama) ? `${C(x.nama)} dianggap variabel, bukan sel. Tulis ${C(`Range("${x.nama.toUpperCase()}").Value`)}.` : `${C(x.nama)} tanpa petik dianggap variabel, dan isinya kosong. Kalau maksudnya teks, tulis ${C(`"${x.nama}"`)}.`); }
        if (/\bval\(/i.test(K)) for (const x of banding) { const teks = q => q.k === "id" && masuk.has(q.n) || q.k === "mem" && q.o && ["value"].includes(q.n) && (q.o.k === "id" && kontrol.has(q.o.n) || q.o.k === "mem" && kontrol.has(q.o.n)), sel = q => q.k === "mem" && q.n === "value" && q.o && (q.o.k === "call" || q.o.n === "activecell"), t = teks(x.a) && sel(x.b) ? x.a : teks(x.b) && sel(x.a) ? x.b : null; if (t) { const nm = t.k === "id" ? t.nama : `${t.o.nama}.Value`; if (t.k === "id" || new RegExp(`val\\(\\s*(me\\.)?${t.o.n}\\b`, "i").test(K)) tambah(`${C(nm)} berisi teks, sedangkan isi selnya angka, jadi tidak pernah dianggap sama. Bungkus dengan Val: ${C(`Val(${nm})`)}.`); } }
      }
    } return o;
  }
  /* Data percobaan siswa tidak boleh memengaruhi nilai: isi tabel dikembalikan ke data awal soal.
     Yang dipakai dari siswa: kode, form, tombol, dan lembar yang dia tambahkan sendiri. */
  function bersih(st, awal) {
    const o = B.klon(st), A = B.klon(awal), sama = (a, b) => a.nama.toLowerCase() === b.nama.toLowerCase(), W = o.buku.lembar;
    o.buku.lembar = W.map(s => { const a = A.lembar.find(x => sama(x, s)); return a ? { ...a, nama: s.nama, btn: s.btn } : s; }); const k = o.buku.lembar.findIndex(s => sama(s, A.lembar[A.aktif || 0])); o.buku.aktif = Math.max(0, k); B.hitung(o.buku); return o;
  }
  /* satu butir periksa: [tulisan, fungsi pengecek -> true atau alasan] */
  async function periksa(st, butir) { const h = []; for (const [t, f, p] of butir) { let r; try { r = await f(() => new Uji(st)); } catch (e) { r = e && e.message ? e.message : String(e); } h.push({ t, ok: r === true, s: r === true ? "" : r || "Belum sesuai.", p: p || 0 }); if (p === undefined && r !== true) break; } return h; }
  return { Uji, periksa, diagnosa, bersih, get batas() { return BATAS; }, set batas(v) { BATAS = v; } };
})();
if (typeof module !== "undefined") module.exports = UJI;

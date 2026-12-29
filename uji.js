/* Penguji: menjalankan makro buatan siswa di salinan buku kerja, dengan isian dan klik yang sudah ditentukan. */
var UJI = (function () {
  "use strict";
  const B = typeof BUKU !== "undefined" ? BUKU : require("./buku.js"), V = typeof VBA !== "undefined" ? VBA : require("./vba.js"), J = typeof JALAN !== "undefined" ? JALAN : require("./jalan.js");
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
      this.m = new J.Mesin({ buku: this.buku, proyek: this.proyek, awas: 400000, host: {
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
  /* satu butir periksa: [tulisan, fungsi pengecek -> true atau alasan] */
  async function periksa(st, butir) { const h = []; for (const [t, f, p] of butir) { let r; try { r = await f(() => new Uji(st)); } catch (e) { r = e && e.message ? e.message : String(e); } h.push({ t, ok: r === true, s: r === true ? "" : r || "Belum sesuai.", p: p || 0 }); if (p === undefined && r !== true) break; } return h; }
  return { Uji, periksa };
})();
if (typeof module !== "undefined") module.exports = UJI;

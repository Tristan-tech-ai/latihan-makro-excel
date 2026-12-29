/* Pelaksana makro: objek Excel (Range, Sheets, UserForm, ...) dan perintah VBA. */
var JALAN = (function () {
  "use strict";
  const V = typeof VBA !== "undefined" ? VBA : require("./vba.js"), B = typeof BUKU !== "undefined" ? BUKU : require("./buku.js");
  const { RErr, CErr, Berhenti, VDate, Nothing, num, str, bool } = V;
  const galat = (n, m) => { throw new RErr(n, m); };
  const WARNA = i => [0, 0x000000, 0xFFFFFF, 0x0000FF, 0x00FF00, 0xFF0000, 0x00FFFF, 0xFF00FF, 0xFFFF00, 0x000080, 0x008000, 0x800000, 0x008080, 0x800080, 0x808000, 0xC0C0C0, 0x808080][i] ?? 0;
  const bgr = n => "#" + [n & 255, n >> 8 & 255, n >> 16 & 255].map(x => x.toString(16).padStart(2, "0")).join(""), keBgr = h => { const n = parseInt(h.slice(1), 16); return (n >> 16 & 255) | (n & 0xFF00) | ((n & 255) << 16); };
  const KONST = { vbokonly: 0, vbokcancel: 1, vbabortretryignore: 2, vbyesnocancel: 3, vbyesno: 4, vbretrycancel: 5, vbcritical: 16, vbquestion: 32, vbexclamation: 48, vbinformation: 64, vbdefaultbutton1: 0, vbdefaultbutton2: 256, vbok: 1, vbcancel: 2, vbabort: 3, vbretry: 4, vbignore: 5, vbyes: 6, vbno: 7, vbcrlf: "\n", vbnewline: "\n", vblf: "\n", vbcr: "\n", vbtab: "\t", vbnullstring: "", vbred: 255, vbgreen: 65280, vbblue: 16711680, vbyellow: 65535, vbwhite: 16777215, vbblack: 0, vbcyan: 16776960, vbmagenta: 16711935, vbmodal: 1, vbmodeless: 0, xlup: -4162, xldown: -4121, xltoleft: -4159, xltoright: -4161, xlnone: -4142, xlpastevalues: -4163, xlpasteall: -4104, xlpasteformats: -4122, xlcenter: -4108, xlleft: -4131, xlright: -4152, xlcontinuous: 1, xlvalues: -4163, xlwhole: 1, xlpart: 2, xlsolid: 1, xlautomatic: -4105, xlthin: 2, xlmedium: -4138, xlformulas: -4123, xlshiftup: -4162, xlshiftdown: -4121, xlsheetvisible: -1, xlsheethidden: 0, xlcalculationautomatic: -4105, xlcalculationmanual: -4135, xlascending: 1, xldescending: 2, xlyes: 1, xlno: 2, xlguess: 0, xlcelltypelastcell: 11, xltop: -4160, xlbottom: -4107, xlcontext: -5002, xlgeneral: 1, xlfilldefault: 0, xlfillcopy: 1, xlfillseries: 2, xlfillvalues: 4, xlthick: 4, xlhairline: 1, xldouble: -4119, xldash: -4115, xledgeleft: 7, xledgetop: 8, xledgebottom: 9, xledgeright: 10, xlinsidevertical: 11, xlinsidehorizontal: 12, xldiagonaldown: 5, xldiagonalup: 6, xlsortonvalues: 0, xlsortnormal: 0, xltoptobottom: 1, xlpinyin: 1, xlvalidatelist: 3, xlvalidalertstop: 1, xlbetween: 1, xltypepdf: 0, xlportrait: 1, xllandscape: 2, true: true, false: false, null: undefined, empty: undefined, nothing: Nothing };
  const ARAH = { "-4162": "atas", "-4121": "bawah", "-4159": "kiri", "-4161": "kanan", 3: "atas", 4: "bawah", 1: "kiri", 2: "kanan" };

  class Rng { constructor(s, a, jns) { this.s = s; this.r1 = a.r1; this.c1 = a.c1; this.r2 = a.r2; this.c2 = a.c2; this.jns = jns; } }
  class Lbr { constructor(s) { this.s = s; } }
  class Obj { constructor(j, x) { this.j = j; Object.assign(this, x); } }
  class Larik { constructor(dims, ty) { this.dims = dims; this.ty = ty; this.d = new Map(); }
    ambil(ix) { if (ix.length !== this.dims.length) galat(9); ix.forEach((i, k) => { if (i < this.dims[k][0] || i > this.dims[k][1]) galat(9); }); const q = ix.join(); return this.d.has(q) ? this.d.get(q) : V.awalTipe(this.ty || "V"); }
    taruh(ix, v) { this.ambil(ix); this.d.set(ix.join(), v); } }
  const dariArray = a => { const l = new Larik([[0, a.length - 1]], "V"); a.forEach((v, i) => l.d.set(String(i), v)); return l; };
  class Ktl { constructor(inst, d) { this.inst = inst; this.d = d; this.n = d.n; this.nl = d.n.toLowerCase(); this.t = d.t; this.items = d.rs0 || []; this.v = d.t === "CheckBox" || d.t === "OptionButton" ? false : d.txt || ""; this.idx = -1; this.cap = d.cap || ""; this.en = d.en !== false; this.vis = d.vis !== false; this.lock = !!d.lock; this.bg = d.bg; this.fg = d.fg; this.pc = d.pc || ""; } }
  class Form { constructor(m, mod) { this.m = m; this.mod = mod; this.nama = mod.nama; this.cap = mod.form.cap; this.bg = mod.form.bg; this.k = mod.form.k.map(d => new Ktl(this, d)); this.per = {}; this.k.forEach(c => this.per[c.nl] = c); this.v = new Map(); this.buka = false; this.mulai = false; } }

  const FUNGSI = new Set("msgbox inputbox val str cstr cint clng cdbl csng ccur cdate cbool cvar trim ltrim rtrim ucase lcase len left right mid instr instrrev replace format formatnumber formatcurrency formatdatetime date now time timer day month year hour minute second weekday monthname datevalue timevalue dateserial timeserial isnumeric isempty isdate isnull isobject iserror abs int fix sqr sgn round rnd randomize chr asc space string strreverse strcomp iif rgb typename array ubound lbound split join datediff dateadd unload load doevents beep choose environ intersect".split(" "));
  const OBJEK = new Set("range cells rows columns activecell activesheet activeworkbook thisworkbook selection sheets worksheets application worksheetfunction me err debug union evaluate calculate activewindow userforms activecontrol excel vba".split(" "));

  class Mesin {
    constructor({ buku, proyek, host, awas }) { this.b = buku; this.py = proyek; this.host = host || {}; this.cache = {}; this.reset(); this.awas = awas || Infinity; }
    reset() { this.mv = {}; this.forms = {}; this.n = 0; this.kal = 0; this.langkah = false; this.klip = null; this.dalam = 0; }
    mod(n) { return this.py.mods.find(m => m.nama.toLowerCase() === n.toLowerCase()); }
    kompil(m) { const c = this.cache[m.nama]; if (c && c.kode === m.kode) { if (c.err) throw c.err; return c.M; } const o = { kode: m.kode }; this.cache[m.nama] = o; try { o.M = V.parse(m.kode || ""); } catch (e) { if (e.kind) { e.mod = m.nama; o.err = e; } throw e; } return o.M; }
    makro() { const o = []; for (const m of this.py.mods) { if (m.jenis === "form") continue; let M = null; try { M = this.kompil(m); } catch (e) { if (!e.kind) throw e; } if (M) { M.daftar.forEach(p => { if (!p.fn && !p.priv && !p.par.length) o.push({ n: p.nama, mod: m.nama }); }); } else { const re = /^[ \t]*(?:public[ \t]+)?sub[ \t]+([a-z]\w*)[ \t]*(?:\([ \t]*\))?/gim; let x; while ((x = re.exec(m.kode))) o.push({ n: x[1], mod: m.nama }); } } return o.sort((a, b) => a.n.localeCompare(b.n)); }
    varMod(m) { if (this.mv[m.nama]) return this.mv[m.nama]; const map = this.mv[m.nama] = new Map(), M = this.kompil(m); for (const s of M.vars) { if (s.k === "const") map.set(s.n, { v: s.v.v, ty: "V", k: true, node: s.v }); else if (s.k === "dim") s.d.forEach(d => map.set(d.n, this.kotak(d))); } return map; }
    kotak(d, dims) { return d.arr ? { v: new Larik(dims || d.arr.map(([a, b]) => [a ? a.v : 0, b.v]), d.ty), ty: "A" } : { v: V.awalTipe(d.ty), ty: d.ty, nama: d.nama }; }
    cariProc(n, m) { let M = this.kompil(m); if (M.procs[n]) return [M.procs[n], m]; for (const q of this.py.mods) { if (q === m || q.jenis !== "std") continue; let N; try { N = this.kompil(q); } catch (e) { if (!e.kind) throw e; if (new RegExp("\\b(sub|function)\\s+" + n + "\\b", "i").test(q.kode)) throw e; continue; } if (N.procs[n] && !N.procs[n].priv) return [N.procs[n], q]; } return null; }

    /* nama yang dipakai harus dikenal (Sub or Function not defined, Variable not defined) */
    cekNama(pr, m) {
      if (pr.cek === this.py.ver && pr.cek !== undefined) return; const M = this.kompil(m), lok = new Set(pr.par.map(p => p.n)); lok.add(pr.n);
      const F = m.form ? new Set(m.form.k.map(c => c.n.toLowerCase())) : null, FP = new Set("caption backcolor controls hide show height width left top tag name unload repaint enabled forecolor activecontrol".split(" "));
      const dim = b => b.forEach(s => { if (s.k === "dim" || s.k === "redim") s.d.forEach(d => lok.add(d.n)); if (s.k === "const") lok.add(s.n); ["b", "e"].forEach(q => Array.isArray(s[q]) && dim(s[q])); (s.cs || []).forEach(c => dim(c.b)); }); dim(pr.isi);
      const gl = (e, l, x) => { const g = new CErr(e, l); g.mod = m.nama; g.kata = x; throw g; };
      const kenal = n => lok.has(n) || M.vars.some(s => s.k === "const" ? s.n === n : s.d.some(d => d.n === n)) || (F && F.has(n)) || n in KONST || FUNGSI.has(n) || OBJEK.has(n) || this.py.mods.some(q => q.nama.toLowerCase() === n || (q.sheet || "").toLowerCase() === n) || !!this.cariProc(n, m) || this.pub(n);
      const E = (x, l) => {
        if (!x || typeof x !== "object") return;
        if (x.k === "id") { if (M.explicit && !kenal(x.n)) gl("Variable not defined", x.l || l, x.nama); return; }
        if (x.k === "call") { if (x.f.k === "id" && !kenal(x.f.n)) gl("Sub or Function not defined", x.f.l || l, x.f.nama); E(x.f, l); x.a.forEach(a => E(a.v, l)); return; }
        if (x.k === "mem") { if (x.o && x.o.k === "id" && !lok.has(x.o.n)) { if (x.o.n === "me" && !F) gl("Invalid use of Me keyword", x.l || l, "Me"); const q = x.o.n === "me" ? m : this.py.mods.find(z => z.jenis === "form" && z.nama.toLowerCase() === x.o.n); if (q && q.form && !FP.has(x.n) && !q.form.k.some(c => c.n.toLowerCase() === x.n) && !this.kompil(q).procs[x.n]) gl("Method or data member not found", x.l || l, x.nama); } E(x.o, l); return; }
        ["a", "b"].forEach(q => x[q] && !Array.isArray(x[q]) && E(x[q], l));
      };
      const S = b => b.forEach(s => { if (s.k === "do" && s.f.k === "id" && !kenal(s.f.n)) gl("Sub or Function not defined", s.l, s.f.nama); if (s.k === "do") { E(s.f, s.l); s.a.forEach(a => E(a.v, s.l)); } else ["a", "v", "c", "z", "st", "c1", "c2", "o", "e"].forEach(q => s[q] && !Array.isArray(s[q]) && typeof s[q] === "object" && E(s[q], s.l)); if (M.explicit && (s.k === "for" || s.k === "each") && !kenal(s.v)) gl("Variable not defined", s.l, s.nama); if (Array.isArray(s.b)) S(s.b); if (Array.isArray(s.e)) S(s.e); (s.cs || []).forEach(c => { if (Array.isArray(c.c)) c.c.forEach(q => { E(q.a, c.l); E(q.b, c.l); }); else E(c.c, c.l); S(c.b); }); });
      S(pr.isi);
    }
    pub(n) { return this.py.mods.some(q => { if (q.jenis !== "std") return false; try { return this.kompil(q).vars.some(s => s.k === "const" ? s.n === n : s.d.some(d => d.n === n)); } catch (e) { return false; } }); }

    /* ---------- menjalankan ---------- */
    async putar(g) { let r = g.next(); while (!r.done) { let v; try { v = await r.value(); } catch (e) { r = g.throw(e); continue; } r = g.next(v); } return r.value; }
    async jalankan(nama, modul, langkah) { const m = modul ? this.mod(modul) : null; this.n = 0; this.langkah = !!langkah; let q = null; if (m) { const p = this.kompil(m).procs[nama.toLowerCase()]; if (p) q = [p, m]; } else for (const x of this.py.mods) { if (x.jenis !== "std") continue; const p = this.kompil(x).procs[nama.toLowerCase()]; if (p) { q = [p, x]; break; } } if (!q) galat(1004, `Cannot run the macro '${nama}'. The macro may not be available in this workbook or all macros may be disabled.`); return this.putar(this.panggil(q[0], q[1], [])); }
    async acara(f, ktl, ev, args) { this.n = 0; return this.putar(this.kejadian(f, ktl, ev, args)); }
    *kejadian(f, ktl, ev, args) { const p = this.kompil(f.mod).procs[(ktl + "_" + ev).toLowerCase()]; if (p) { this.cekNama(p, f.mod); yield* this.panggil(p, f.mod, (args || []).slice(0, p.par.length), f); return true; } return false; }
    *panggil(pr, m, args, f) {
      this.cekNama(pr, m); if (++this.dalam > 200) { this.dalam = 0; galat(28, "Out of stack space"); }
      const env = { v: new Map(), m, M: this.kompil(m), f, w: [], pr, on: null };
      if (args.length > pr.par.length) { throw Object.assign(new CErr("Wrong number of arguments or invalid property assignment", pr.l), { mod: m.nama }); }
      for (let i = 0; i < pr.par.length; i++) { const p = pr.par[i], a = args[i]; if (!a) { if (!p.opt) throw Object.assign(new CErr("Argument not optional", this.pos ? this.pos.l : pr.l), { mod: this.pos ? this.pos.mod : m.nama }); env.v.set(p.n, { v: p.def ? yield* this.ev(p.def, env) : V.awalTipe(p.ty), ty: p.ty }); } else if (a.ktk && p.ref && (a.ktk.ty === p.ty || p.ty === "V")) env.v.set(p.n, a.ktk); else env.v.set(p.n, { v: V.keTipe(p.ty === "V" || p.ty[0] === "O" ? a.v : yield* this.def(a.v), p.ty), ty: p.ty }); }
      if (pr.fn) env.v.set(pr.n, { v: V.awalTipe(pr.ty || "V"), ty: pr.ty || "V" });
      if (this.langkah) yield () => this.host.langkah({ mod: m.nama, l: pr.l });
      let i = 0, r;
      const lompat = n => { const k = pr.isi.findIndex(s => s.k === "label" && s.n === n); if (k < 0) throw Object.assign(new CErr("Label not defined", pr.l), { mod: m.nama }); return k; };
      while (i < pr.isi.length) {
        try { r = yield* this.st(pr.isi[i], env); i++; } catch (e) {
          if (e instanceof RErr && env.on && env.on.m === "goto" && env.on.n !== "0") { this.err = e; i = lompat(env.on.n); env.on = null; continue; } throw e;
        }
        if (r) { if (r.goto) { i = lompat(r.goto); r = null; continue; } break; }
      }
      if (this.langkah && !r) yield () => this.host.langkah({ mod: m.nama, l: pr.le });
      this.dalam--; return pr.fn ? env.v.get(pr.n).v : undefined;
    }
    *blok(b, env) { for (const s of b) { const r = yield* this.st(s, env); if (r) return r; } }
    *st(s, env) {
      this.envKini = env;
      this.pos = { mod: env.m.nama, l: s.l };
      if (++this.n % 4000 === 0) { if (this.n >= this.awas) { const e = new RErr(-1, "Makro berputar terus"); e.lama = true; throw e; } if (this.host.napas) yield () => this.host.napas(this.n); }
      if (s.k !== "dim" && s.k !== "label" && (this.langkah || (this.henti && this.henti(env.m.nama, s.l)))) yield () => this.host.langkah({ mod: env.m.nama, l: s.l });
      try { return yield* this.st1(s, env); } catch (e) { if ((e instanceof RErr || e instanceof RangeError) && !e.pos) { e.pos = { mod: env.m.nama, l: s.k === "if" && !s.satu ? this.pos.l : this.pos.l }; } if (e instanceof RErr && env.on && env.on.m === "next" && !e.lama && !["if", "for", "each", "loop", "select", "with"].includes(s.k)) { this.err = e; return; } throw e; }
    }
    *ulang(ln, env) { this.pos = { mod: env.m.nama, l: ln }; if (this.langkah) yield () => this.host.langkah({ mod: env.m.nama, l: ln }); }
    *st1(s, env) {
      switch (s.k) {
        case "dim": for (const d of s.d) { let dm; if (d.arr) { dm = []; for (const [a, b] of d.arr) dm.push([a ? num(yield* this.nil(a, env)) : 0, num(yield* this.nil(b, env))]); } env.v.set(d.n, this.kotak(d, dm)); } return;
        case "redim": for (const d of s.d) { const dm = []; for (const [a, b] of d.arr || []) dm.push([a ? num(yield* this.nil(a, env)) : 0, num(yield* this.nil(b, env))]); const k = this.box(d.n, env) || { ty: "A" }, l = new Larik(dm, k.v instanceof Larik ? k.v.ty : d.ty); if (s.pr && k.v instanceof Larik) k.v.d.forEach((v, q) => l.d.set(q, v)); k.v = l; if (!this.box(d.n, env)) env.v.set(d.n, k); } return;
        case "const": env.v.set(s.n, { v: yield* this.nil(s.v, env), ty: s.ty, k: true }); return;
        case "let": { const v = yield* this.nil(s.v, env); yield* this.taruh(s.a, v, env); return; }
        case "set": { const v = yield* this.ev(s.v, env); if (v === undefined || typeof v !== "object" || v instanceof VDate || v instanceof Larik) galat(v instanceof Larik ? 13 : 424); if (s.a.k === "id") { const k = this.box(s.a.n, env) || this.boxBaru(s.a, env); k.v = v; } else galat(438); return; }
        case "do": yield* this.aksi(s, env); return;
        case "if": for (const c of s.cs) { this.pos = { mod: env.m.nama, l: c.l }; if (this.langkah && c !== s.cs[0]) yield () => this.host.langkah({ mod: env.m.nama, l: c.l }); if (bool(yield* this.nil(c.c, env))) return yield* this.blok(c.b, env); } if (s.e) return yield* this.blok(s.e, env); return;
        case "select": {
          const v = yield* this.nil(s.v, env), tv = this.tp(s.v, env);
          for (const c of s.cs) { let ok = !c.c; if (c.c) for (const q of c.c) { this.pos = { mod: env.m.nama, l: c.l }; const a = yield* this.nil(q.a, env), ta = this.tp(q.a, env); if (q.o === "to") { const z = yield* this.nil(q.b, env); ok = this.banding(v, a, tv, ta, ">=") && this.banding(v, z, tv, this.tp(q.b, env), "<="); } else ok = this.banding(v, a, tv, ta, q.o); if (ok) break; } if (ok) return yield* this.blok(c.b, env); } return;
        }
        case "for": {
          const a = num(yield* this.nil(s.a, env)), z = num(yield* this.nil(s.z, env)), st = s.st ? num(yield* this.nil(s.st, env)) : 1; const k = this.box(s.v, env) || this.boxBaru({ n: s.v, nama: s.nama }, env); k.v = V.keTipe(a, k.ty);
          while (st >= 0 ? num(k.v) <= z + 1e-12 : num(k.v) >= z - 1e-12) { const r = yield* this.blok(s.b, env); if (r) { if (r === "for") return; return r; } yield* this.ulang(s.ln, env); k.v = V.keTipe(num(k.v) + st, k.ty); if (!s.b.length && ++this.n % 4000 === 0 && this.host.napas) yield () => this.host.napas(this.n); } return;
        }
        case "each": { const o = yield* this.ev(s.e, env), k = this.box(s.v, env) || this.boxBaru({ n: s.v, nama: s.nama }, env); for (const x of this.anggota(o)) { k.v = x; const r = yield* this.blok(s.b, env); if (r) { if (r === "for") return; return r; } yield* this.ulang(s.ln, env); } return; }
        case "loop": for (;;) { if (s.pre) { this.pos = { mod: env.m.nama, l: s.l }; const c = bool(yield* this.nil(s.c1, env)); if (s.pre === "while" ? !c : c) return; } const r = yield* this.blok(s.b, env); if (r) { if (r === "do") return; return r; } yield* this.ulang(s.ln, env); if (++this.n % 4000 === 0) { if (this.n >= this.awas) { const e = new RErr(-1, "Makro berputar terus"); e.lama = true; throw e; } if (this.host.napas) yield () => this.host.napas(this.n); } if (s.post) { const c = bool(yield* this.nil(s.c2, env)); if (s.post === "while" ? !c : c) return; } if (this.langkah && s.pre) yield () => this.host.langkah({ mod: env.m.nama, l: s.l }); }
        case "with": { env.w.push(yield* this.ev(s.o, env)); try { return yield* this.blok(s.b, env); } finally { env.w.pop(); } }
        case "exit": return s.w === "function" ? "sub" : s.w;
        case "goto": return { goto: s.n };
        case "onerr": env.on = s.m === "goto" && s.n === "0" ? null : s; return;
        case "resume": return;
        case "end": throw new Berhenti();
        case "stop": yield () => this.host.langkah && this.host.langkah({ mod: env.m.nama, l: s.l }); return;
        case "label": return;
      }
    }
    anggota(o) { if (o instanceof Rng) { const a = [], j = o.jns, mx = B.batas(o.s); if (j === "baris") { for (let r = o.r1; r <= Math.min(o.r2, Math.max(mx.r, o.r1)); r++) a.push(new Rng(o.s, { r1: r, r2: r, c1: o.c1, c2: o.c2 })); return a; } const r2 = o.r2 === B.MAXR ? mx.r : o.r2, c2 = o.c2 === B.MAXC ? mx.c : o.c2; for (let r = o.r1; r <= r2; r++) for (let c = o.c1; c <= c2; c++) a.push(new Rng(o.s, { r1: r, r2: r, c1: c, c2: c })); return a; } if (o instanceof Obj && o.j === "sheets") return this.b.lembar.map(s => new Lbr(s)); if (o instanceof Obj && o.j === "controls") return o.f.k; if (o instanceof Larik) return [...Array(o.dims[0][1] - o.dims[0][0] + 1)].map((_, i) => o.ambil([i + o.dims[0][0]])); galat(438); }
    *aksi(s, env) {
      const f = s.f;
      if (f.k === "id") {
        const p = this.box(f.n, env) ? null : this.cariProc(f.n, env.m);
        if (p) { yield* this.panggil(p[0], p[1], yield* this.argProc(s.a, env), p[1] === env.m ? env.f : undefined); return; }
        if (f.n === "unload" || f.n === "load") { if (!s.a.length) galat(449); const o = yield* this.ev(s.a[0].v, env); if (!(o instanceof Form)) galat(424); if (f.n === "unload") yield* this.tutup(o, 1); else yield* this.siapForm(o); return; }
        if (FUNGSI.has(f.n)) { yield* this.fungsi(f.n, yield* this.arg(s.a, env), env); return; }
        const o = yield* this.id(f, env); if (o && typeof o === "object" && s.polos) return; if (s.a.length) yield* this.index(o, yield* this.arg(s.a, env), env); return;
      }
      if (f.k === "mem") { const o = f.o ? yield* this.ev(f.o, env) : this.dgn(env); yield* this.anggotaObj(o, f.n, yield* this.arg(s.a, env), env, true); return; }
      yield* this.ev(s.a.length ? { k: "call", f, a: s.a } : f, env);
    }
    dgn(env) { if (!env.w.length) throw Object.assign(new CErr("Invalid or unqualified reference", this.pos.l), { mod: env.m.nama }); return env.w[env.w.length - 1]; }
    *arg(a, env) { const o = []; o.nm = {}; for (const x of a) { const v = x.v ? yield* this.ev(x.v, env) : undefined; if (x.n) o.nm[x.n] = v; else { o.push(v); } } return o; }
    *argProc(a, env) { const o = []; for (const x of a) { if (!x.v) { o.push(null); continue; } if (x.v.k === "id") { const k = this.box(x.v.n, env); if (k) { o.push({ v: k.v, ktk: k }); continue; } } o.push({ v: yield* this.ev(x.v, env) }); } return o; }
    /* ---------- variabel ---------- */
    box(n, env) { let k = env.v.get(n); if (k) return k; if (env.f && env.f.v.size && env.f.v.has(n)) return env.f.v.get(n); if (env.m.jenis === "form" && env.f) { const c = this.kompil(env.m).vars; if (!env.f.siap) { env.f.siap = true; c.forEach(s => { if (s.k === "dim") s.d.forEach(d => env.f.v.set(d.n, this.kotak(d))); else if (s.k === "const") env.f.v.set(s.n, { v: s.v.v, ty: "V", k: true }); }); if (env.f.v.has(n)) return env.f.v.get(n); } } else { k = this.varMod(env.m).get(n); if (k) return k; } for (const q of this.py.mods) if (q !== env.m && q.jenis === "std") { let mp; try { mp = this.varMod(q); } catch (e) { continue; } if (mp.has(n)) return mp.get(n); } return null; }
    boxBaru(x, env) { const k = { v: undefined, ty: "V", nama: x.nama }; env.v.set(x.n, k); return k; }
    *taruh(a, v, env) {
      if (a.k === "id") { const k = this.box(a.n, env); if (k) { if (k.k) throw Object.assign(new CErr("Assignment to constant not permitted", this.pos.l), { mod: env.m.nama }); if (k.v && typeof k.v === "object" && !(k.v instanceof VDate) && !(k.v instanceof Larik) && k.v !== Nothing && !k.v.galat) { yield* this.setDef(k.v, v, env); return; } if (k.ty[0] === "O") galat(91); k.v = v instanceof Larik ? v : V.keTipe(v, k.ty); return; } const o = this.objek(a.n, env); if (o !== undefined) { yield* this.setDef(o, v, env); return; } if (a.n in KONST || (FUNGSI.has(a.n) && !["date", "time", "str", "val", "day", "month", "year", "left", "right"].includes(a.n))) throw Object.assign(new CErr(a.n in KONST ? "Assignment to constant not permitted" : "Function call on left-hand side of assignment must return Variant or Object", this.pos.l), { mod: env.m.nama }); this.boxBaru(a, env).v = v; return; }
      if (a.k === "mem") { const o = a.o ? yield* this.ev(a.o, env) : this.dgn(env); yield* this.set(o, a.n, v, env); return; }
      if (a.k === "call") { if (a.f.k === "id") { const k = this.box(a.f.n, env); if (k && k.v instanceof Larik) { const ix = []; for (const x of a.a) ix.push(V.bulat(num(yield* this.nil(x.v, env)))); k.v.taruh(ix, V.keTipe(v, k.v.ty || "V")); return; } } if (a.f.k === "mem" && a.f.n === "list") { const o = yield* this.ev(a.f.o, env); const g = yield* this.arg(a.a, env); if (o instanceof Ktl) { if (!(g[0] in o.items)) galat(381); o.items[g[0]] = str(v); this.segar(o.inst); return; } } const o = yield* this.ev(a, env); yield* this.setDef(o, v, env); return; }
      throw Object.assign(new CErr("Expected: =", this.pos.l), { mod: env.m.nama });
    }
    *setDef(o, v, env) { if (o instanceof Rng) { this.isiR(o, v); return; } if (o instanceof Ktl) { yield* this.set(o, o.t === "Label" || o.t === "CommandButton" || o.t === "Frame" ? "caption" : "value", v, env); return; } galat(o === Nothing ? 91 : 438); }
    objek(n, env) {
      if (env.f) { if (n === "me") return env.f; if (env.f.per[n]) return env.f.per[n]; }
      const q = this.py.mods.find(m => m.jenis === "form" && m.nama.toLowerCase() === n); if (q) return this.inst(q);
      const sh = () => this.b.lembar[this.b.aktif], p = sh().pil;
      switch (n) {
        case "activecell": return new Rng(sh(), { r1: p.r, c1: p.c, r2: p.r, c2: p.c }); case "selection": return new Rng(sh(), p); case "activesheet": return new Lbr(sh());
        case "sheets": case "worksheets": return new Obj("sheets"); case "thisworkbook": case "activeworkbook": return new Obj("buku"); case "application": case "excel": return new Obj("app"); case "worksheetfunction": return new Obj("wsf"); case "err": return new Obj("err"); case "debug": return new Obj("debug"); case "activewindow": return new Obj("win");
        case "cells": return new Rng(sh(), { r1: 1, c1: 1, r2: B.MAXR, c2: B.MAXC }, "sel"); case "rows": return new Rng(sh(), { r1: 1, c1: 1, r2: B.MAXR, c2: B.MAXC }, "baris"); case "columns": return new Rng(sh(), { r1: 1, c1: 1, r2: B.MAXR, c2: B.MAXC }, "kolom"); case "range": return new Obj("range0", { s: sh() });
      }
      const m = this.py.mods.find(m => (m.jenis === "sheet") && m.nama.toLowerCase() === n); if (m) { const s = this.b.lembar.find(s => s.nama === m.sheet); if (s) return new Lbr(s); }
      return undefined;
    }
    inst(q) { const k = q.nama; if (!this.forms[k] || this.forms[k].mod !== q || this.forms[k].bekas) this.forms[k] = new Form(this, q); return this.forms[k]; }
    *id(x, env) {
      const k = this.box(x.n, env); if (k) { if (k.node && k.v === undefined) k.v = yield* this.nil(k.node, env); return k.v; } const o = this.objek(x.n, env); if (o !== undefined) return o;
      if (x.n in KONST) return KONST[x.n];
      const p = this.cariProc(x.n, env.m); if (p) { if (!p[0].fn) throw Object.assign(new CErr("Expected Function or variable", this.pos.l), { mod: env.m.nama }); return yield* this.panggil(p[0], p[1], [], p[1] === env.m ? env.f : undefined); }
      if (FUNGSI.has(x.n)) return yield* this.fungsi(x.n, Object.assign([], { nm: {} }), env);
      return this.boxBaru(x, env).v;
    }
    /* ---------- ekspresi ---------- */
    *def(v) { if (v instanceof Rng) return this.baca(v); if (v instanceof Ktl) return this.nilK(v); if (v === Nothing) galat(91); if (v instanceof Form || v instanceof Lbr || v instanceof Obj) galat(438); return v; }
    *nil(x, env) { return yield* this.def(yield* this.ev(x, env)); }
    *ev(x, env) {
      switch (x.k) {
        case "num": case "str": return x.v; case "date": return new VDate(x.v); case "kur": return yield* this.nil(x.a, env);
        case "id": return yield* this.id(x, env);
        case "mem": { const o = x.o ? yield* this.ev(x.o, env) : this.dgn(env); return yield* this.anggotaObj(o, x.n, Object.assign([], { nm: {} }), env); }
        case "call": {
          if (x.f.k === "id") {
            const k = this.box(x.f.n, env); if (k && !(env.pr.fn && env.pr.n === x.f.n)) return yield* this.index(k.v, yield* this.arg(x.a, env), env);
            const p = this.cariProc(x.f.n, env.m); if (p) { if (!p[0].fn) throw Object.assign(new CErr("Expected Function or variable", this.pos.l), { mod: env.m.nama }); return yield* this.panggil(p[0], p[1], yield* this.argProc(x.a, env), p[1] === env.m ? env.f : undefined); }
            const o = this.objek(x.f.n, env); if (o !== undefined) return yield* this.index(o, yield* this.arg(x.a, env), env);
            if (FUNGSI.has(x.f.n)) { if (x.f.n === "iif") { const c = bool(yield* this.nil(x.a[0].v, env)); return yield* this.nil(x.a[c ? 1 : 2].v, env); } return yield* this.fungsi(x.f.n, yield* this.arg(x.a, env), env); }
            throw Object.assign(new CErr("Sub or Function not defined", this.pos.l), { mod: env.m.nama });
          }
          if (x.f.k === "mem") { const o = x.f.o ? yield* this.ev(x.f.o, env) : this.dgn(env); return yield* this.anggotaObj(o, x.f.n, yield* this.arg(x.a, env), env); }
          return yield* this.index(yield* this.ev(x.f, env), yield* this.arg(x.a, env), env);
        }
        case "un": { const a = yield* this.nil(x.a, env); if (x.op === "-") return -num(a); return typeof a === "boolean" ? !a : ~V.bulat(num(a)); }
        case "bin": {
          if (x.op === "is") { const a = yield* this.ev(x.a, env), b = yield* this.ev(x.b, env); if (typeof a !== "object" || typeof b !== "object") galat(424); return a === b; }
          const a = yield* this.nil(x.a, env), b = yield* this.nil(x.b, env);
          switch (x.op) {
            case "and": return typeof a === "boolean" && typeof b === "boolean" ? a && b : typeof a === "boolean" || typeof b === "boolean" ? bool(a) && bool(b) : V.bulat(num(a)) & V.bulat(num(b));
            case "or": return typeof a === "boolean" || typeof b === "boolean" ? bool(a) || bool(b) : V.bulat(num(a)) | V.bulat(num(b)); case "xor": return bool(a) !== bool(b);
            case "&": return str(a) + str(b);
            case "+": if (typeof a === "string" && typeof b === "string") return a + b; if (typeof a === "string" && b === undefined) return a; if (typeof b === "string" && a === undefined) return b; if (a instanceof VDate || b instanceof VDate) return new VDate(num(a) + num(b)); return this.hsl(num(a) + num(b), x, env);
            case "-": if (a instanceof VDate && b instanceof VDate) return a.n - b.n; if (a instanceof VDate) return new VDate(a.n - num(b)); return this.hsl(num(a) - num(b), x, env);
            case "*": return this.hsl(num(a) * num(b), x, env); case "/": { const d = num(b); if (d === 0) galat(num(a) === 0 ? 6 : 11); return num(a) / d; }
            case "\\": { const d = V.bulat(num(b)); if (!d) galat(11); return Math.trunc(V.bulat(num(a)) / d); } case "mod": { const d = V.bulat(num(b)); if (!d) galat(11); return V.bulat(num(a)) % d; } case "^": return num(a) ** num(b);
            case "like": return new RegExp("^" + str(b).replace(/[.+^${}()|\\]/g, "\\$&").replace(/\*/g, "[^]*").replace(/\?/g, ".").replace(/#/g, "\\d") + "$").test(str(a));
            default: return this.banding(a, b, this.tp(x.a, env), this.tp(x.b, env), x.op);
          }
        }
        case "new": galat(429, "ActiveX component can't create object");
      }
    }
    /* Integer dikali/ditambah Integer melimpah di atas 32767, sama seperti VBA */
    kecil(x, env) { if (x.k === "num") return Number.isInteger(x.v) && Math.abs(x.v) <= 32767; if (x.k === "id") { const k = this.box(x.n, env); return !!k && k.ty === "I"; } if (x.k === "kur" || (x.k === "un" && x.op === "-")) return this.kecil(x.a, env); if (x.k === "bin" && ["+", "-", "*"].includes(x.op)) return this.kecil(x.a, env) && this.kecil(x.b, env); return false; }
    hsl(n, x, env) { if (Math.abs(n) > 32767 && this.kecil(x.a, env) && this.kecil(x.b, env)) galat(6); return n; }
    tp(x, env) {
      switch (x.k) {
        case "str": return "S"; case "num": case "date": return "N"; case "kur": case "un": return this.tp(x.a, env);
        case "id": { const k = this.box(x.n, env); if (k) return k.k ? (typeof k.v === "string" ? "S" : "N") : k.ty === "S" ? "S" : "ILDTB".includes(k.ty) ? "N" : "V"; if (x.n in KONST) return typeof KONST[x.n] === "string" ? "S" : "N"; if (["date", "now", "time"].includes(x.n)) return "V"; return "V"; }
        case "call": if (x.f.k === "id") { const k = this.box(x.f.n, env); if (k && k.v instanceof Larik) return k.v.ty === "S" ? "S" : "ILD".includes(k.v.ty) ? "N" : "V"; if (["inputbox", "cstr", "typename", "monthname"].includes(x.f.n)) return "S"; if (["val", "len", "cint", "clng", "cdbl", "csng", "ccur", "instr", "ubound", "lbound", "asc", "rgb", "isnumeric", "isempty", "isdate", "msgbox"].includes(x.f.n)) return "N"; const p = this.cariProc(x.f.n, env.m); if (p && p[0].fn) return p[0].ty === "S" ? "S" : p[0].ty && "ILDTB".includes(p[0].ty) ? "N" : "V"; } return "V";
        case "mem": return ["text", "caption", "name", "address", "tag"].includes(x.n) ? (x.n === "text" ? "S" : "S") : ["row", "column", "count", "listindex", "listcount"].includes(x.n) ? "N" : "V";
        case "bin": if (x.op === "&") return this.tp(x.a, env) === "S" || this.tp(x.b, env) === "S" ? "S" : "V"; if (["+", "-", "*", "/", "\\", "mod", "^"].includes(x.op)) { const a = this.tp(x.a, env), b = this.tp(x.b, env); return x.op === "+" && a === "S" && b === "S" ? "S" : a === "V" || b === "V" ? "V" : "N"; } return "N";
      } return "V";
    }
    banding(a, b, ta, tb, op) {
      if (a && a.galat || b && b.galat) galat(13); const ao = a, bo = b; if (a instanceof VDate) a = a.n; if (b instanceof VDate) b = b.n;
      if (a === undefined) a = typeof b === "string" ? "" : 0; if (b === undefined) b = typeof a === "string" ? "" : 0;
      if (typeof a === "boolean") a = a ? -1 : 0; if (typeof b === "boolean") b = b ? -1 : 0;
      let c; if (typeof a === typeof b) c = a < b ? -1 : a > b ? 1 : 0;
      else { const as = typeof a === "string", ts = as ? ta : tb, tn = as ? tb : ta; if (ts === "V" && tn === "V") c = as ? 1 : -1; else if (ts === "S" && tn === "V") { const x = str(ao), y = str(bo); c = x < y ? -1 : x > y ? 1 : 0; } else { const x = num(a), y = num(b); c = x < y ? -1 : x > y ? 1 : 0; } }
      return op === "=" ? c === 0 : op === "<>" ? c !== 0 : op === "<" ? c < 0 : op === ">" ? c > 0 : op === "<=" ? c <= 0 : c >= 0;
    }
    /* ---------- Range ---------- */
    baca(r) { const s = r.s; if (r.r1 === r.r2 && r.c1 === r.c2) { const x = B.cel(s, r.r1, r.c1); if (!x) return undefined; const v = x.v === null ? undefined : x.v; if (typeof v === "number" && x.g && B.isTgl(x.g.nf)) return new VDate(v); return v; } const r2 = Math.min(r.r2, r.r1 + 9999), c2 = Math.min(r.c2, r.c1 + 99), l = new Larik([[1, r2 - r.r1 + 1], [1, c2 - r.c1 + 1]], "V"); for (let i = r.r1; i <= r2; i++) for (let j = r.c1; j <= c2; j++) { const v = this.baca(new Rng(s, { r1: i, r2: i, c1: j, c2: j })); if (v !== undefined) l.d.set([i - r.r1 + 1, j - r.c1 + 1].join(), v); } return l; }
    tiap(r, f) { const m = B.batas(r.s), r2 = r.r2 === B.MAXR ? Math.max(m.r, r.r1) : r.r2, c2 = r.c2 === B.MAXC ? Math.max(m.c, r.c1) : r.c2; if ((r2 - r.r1 + 1) * (c2 - r.c1 + 1) > 200000) galat(1004); for (let i = r.r1; i <= r2; i++) for (let j = r.c1; j <= c2; j++) f(i, j); }
    isiR(r, v) { if (v && typeof v === "object" && !(v instanceof VDate) && !(v instanceof Larik)) galat(1004); this.tiap(r, (i, j) => { let w = v; if (v instanceof Larik) { const d = v.dims, a = i - r.r1, b = j - r.c1; w = d.length === 1 ? (b + d[0][0] <= d[0][1] ? v.ambil([b + d[0][0]]) : undefined) : (a + d[0][0] <= d[0][1] && b + d[1][0] <= d[1][1] ? v.ambil([a + d[0][0], b + d[1][0]]) : undefined); } B.isi(r.s, i, j, w); }); this.ubah(); }
    ubah() { B.hitung(this.b); if (this.host.ubah) this.host.ubah(); }
    ge(s, a, m) { if (a.r1 < 1 || a.c1 < 1 || a.r2 > B.MAXR || a.c2 > B.MAXC) galat(1004, m); return new Rng(s, a); }
    range(s, a, dasar, glob) {
      const pesan = `Method 'Range' of object '_${glob ? "Global" : "Worksheet"}' failed`; if (!a.length) galat(449);
      const satu = x => { if (x instanceof Rng) return x; const q = B.bacaRange(str(x instanceof Ktl ? this.nilK(x) : x)); if (!q) galat(1004, pesan); if (q.s) { const t = this.b.lembar.find(z => z.nama.toLowerCase() === q.s.toLowerCase()); if (!t) galat(1004, pesan); return new Rng(t, q); } return new Rng(s, q); };
      let q = satu(a[0]); if (a.length > 1) { const z = satu(a[1]); q = new Rng(q.s, { r1: Math.min(q.r1, z.r1), c1: Math.min(q.c1, z.c1), r2: Math.max(q.r2, z.r2), c2: Math.max(q.c2, z.c2) }); }
      if (dasar && !(a[0] instanceof Rng)) q = this.ge(dasar.s, { r1: q.r1 + dasar.r1 - 1, c1: q.c1 + dasar.c1 - 1, r2: q.r2 + dasar.r1 - 1, c2: q.c2 + dasar.c1 - 1 }); return q;
    }
    sel(o, a) { if (!a.length) return o; const kl = x => typeof x === "string" && !/^\d+$/.test(x) ? B.nomor(x) : V.bulat(num(x)); const d = x => x instanceof Rng ? this.baca(x) : x instanceof Ktl ? this.nilK(x) : x; let r, c; if (a.length === 1) { const n = V.bulat(num(d(a[0]))), w = o.c2 - o.c1 + 1; r = Math.floor((n - 1) / w) + 1; c = (n - 1) % w + 1; } else { r = V.bulat(num(d(a[0]))); c = kl(d(a[1])); } const y = o.r1 + r - 1, x = o.c1 + c - 1; return this.ge(o.s, { r1: y, c1: x, r2: y, c2: x }); }
    *index(o, a, env) {
      if (o instanceof Larik) { const ix = []; for (const x of a) ix.push(V.bulat(num(yield* this.def(x)))); return o.ambil(ix); }
      if (o instanceof Obj && o.j === "range0") return this.range(o.s, a, null, true);
      if (o instanceof Rng) { if (o.jns === "baris" || o.jns === "kolom") { let x = yield* this.def(a[0]); const m = String(x).match(/^(\w+):(\w+)$/), n = z => o.jns === "kolom" && isNaN(z) ? B.nomor(String(z)) : V.bulat(num(z)); const p = m ? [n(m[1]), n(m[2])] : [n(x), n(x)]; return o.jns === "baris" ? this.ge(o.s, { r1: o.r1 + p[0] - 1, r2: o.r1 + p[1] - 1, c1: o.c1, c2: o.c2 }) : this.ge(o.s, { c1: o.c1 + p[0] - 1, c2: o.c1 + p[1] - 1, r1: o.r1, r2: o.r2 }); } return this.sel(o, a); }
      if (o instanceof Obj && o.j === "sheets") { const x = yield* this.def(a[0]); const s = typeof x === "string" ? this.b.lembar.find(s => s.nama.toLowerCase() === x.toLowerCase()) : this.b.lembar[V.bulat(num(x)) - 1]; if (!s) galat(9); return new Lbr(s); }
      if (o instanceof Obj && o.j === "controls") { const x = yield* this.def(a[0]); const c = typeof x === "string" ? o.f.per[x.toLowerCase()] : o.f.k[V.bulat(num(x))]; if (!c) galat(-2147024809, "Could not find the specified object."); return c; }
      if (o === undefined || typeof o !== "object") galat(13); if (o === Nothing) galat(91); galat(438);
    }
    *anggotaObj(o, n, a, env, aksi) {
      if (o === undefined || o === null || typeof o !== "object" || o instanceof VDate || o instanceof Larik) galat(424); if (o === Nothing) galat(91);
      const A = (i, nm) => a[i] !== undefined ? a[i] : a.nm && a.nm[nm], N = function* (m, i, nm, d) { const v = A(i, nm); return v === undefined ? d : num(yield* m.def(v)); };
      if (o instanceof Rng) return yield* this.rng(o, n, a, A, N, env, aksi);
      if (o instanceof Lbr) {
        const s = o.s, L = this.b.lembar;
        switch (n) {
          case "range": return this.range(s, a); case "cells": return this.sel(new Rng(s, { r1: 1, c1: 1, r2: B.MAXR, c2: B.MAXC }, "sel"), a); case "rows": case "columns": { const q = new Rng(s, { r1: 1, c1: 1, r2: B.MAXR, c2: B.MAXC }, n === "rows" ? "baris" : "kolom"); return a.length ? yield* this.index(q, a, env) : q; }
          case "name": return s.nama; case "index": return L.indexOf(s) + 1; case "visible": return s.sembunyi ? 0 : -1; case "usedrange": { const m = B.batas(s); return new Rng(s, { r1: 1, c1: 1, r2: m.r, c2: m.c }); }
          case "select": case "activate": if (s.sembunyi) galat(1004, "Select method of Worksheet class failed"); this.b.aktif = L.indexOf(s); this.ubah(); return true;
          case "paste": { const d = A(0, "destination"); this.tempel(d instanceof Rng ? d : new Rng(s, s.pil)); return true; }
          case "protect": case "unprotect": case "calculate": case "printout": case "printpreview": case "exportasfixedformat": case "showalldata": return true; case "autofiltermode": return false; case "codename": { const m = this.py.mods.find(m => m.sheet === s.nama); return m ? m.nama : ""; }
          case "sort": return s.urutan_ || Object.defineProperty(s, "urutan_", { value: new Obj("urut", { s, kunci: [], hdr: 2 }), configurable: true }).urutan_; case "shapes": case "listobjects": case "pagesetup": case "tab": case "hpagebreaks": case "chartobjects": case "names": case "comments": case "buttons": case "autofilter": case "outline": { const q = new Obj("diam"); return q; }
          case "delete": { if (L.length < 2) galat(1004, "A workbook must contain at least one visible worksheet."); const i = L.indexOf(s); L.splice(i, 1); if (this.b.aktif >= L.length || this.b.aktif > i) this.b.aktif = Math.max(0, this.b.aktif - 1); this.ubah(); return true; } case "next": return L.indexOf(s) + 1 < L.length ? new Lbr(L[L.indexOf(s) + 1]) : Nothing; case "parent": return new Obj("buku");
        } galat(438);
      }
      if (o instanceof Ktl) return yield* this.ktl(o, n, a, A, env);
      if (o instanceof Form) {
        if (o.per[n]) return o.per[n];
        switch (n) { case "show": yield* this.tampil(o); return; case "hide": o.buka = false; if (this.host.tutupForm) this.host.tutupForm(o); return; case "controls": { const q = new Obj("controls", { f: o }); return a.length ? yield* this.index(q, a, env) : q; } case "caption": return o.cap; case "name": return o.nama; case "backcolor": return keBgr(o.bg || "#f0f0f0"); case "repaint": return; case "width": return o.mod.form.w; case "height": return o.mod.form.h; case "visible": return o.buka; case "activecontrol": return o.fokus || Nothing; case "tag": return ""; }
        const p = this.kompil(o.mod).procs[n]; if (p) return yield* this.panggil(p, o.mod, a.map(v => ({ v })), o); galat(438);
      }
      switch (o.j) {
        case "sheets": if (n === "count") return this.b.lembar.length; if (n === "add") { let i = 1; while (this.b.lembar.some(s => s.nama === "Sheet" + i)) i++; const s = B.lembar("Sheet" + i); this.b.lembar.splice(this.b.aktif, 0, s); this.ubah(); return new Lbr(s); } break;
        case "buku": if (n === "sheets" || n === "worksheets") { const q = new Obj("sheets"); return a.length ? yield* this.index(q, a, env) : q; } if (n === "name") return this.b.nama; if (n === "activesheet") return this.objek("activesheet", env); if (["save", "activate", "close", "saveas", "protect", "unprotect"].includes(n)) return true; if (n === "path") return "C:\\UAS"; if (n === "saved") return true; break;
        case "app": if (["activecell", "activesheet", "selection", "sheets", "worksheets", "cells", "rows", "columns", "range", "thisworkbook", "activeworkbook"].includes(n)) { const q = this.objek(n, env); return a.length ? yield* this.index(q, a, env) : q; } if (n === "worksheetfunction") return new Obj("wsf"); if (n === "inputbox") { const v = yield* this.fungsi("inputbox", Object.assign(a.slice(0, 3), { nm: a.nm }), env, true), t = yield* N(this, 7, "type", 2); if (v === null) return false; if (t === 1) return num(v); return v; } if (n === "goto") { let q = A(0, "reference"); if (typeof q === "string") { const m = q.match(/^(?:'?([^'!]+)'?!)?R(\d+)C(\d+)(?::R(\d+)C(\d+))?$/i), s = m && m[1] ? this.b.lembar.find(z => z.nama.toLowerCase() === m[1].toLowerCase()) : this.b.lembar[this.b.aktif]; if (m && s) q = new Rng(s, { r1: +m[2], c1: +m[3], r2: +(m[4] || m[2]), c2: +(m[5] || m[3]) }); else q = this.range(this.b.lembar[this.b.aktif], [q], null, true); } if (q instanceof Rng) { this.b.aktif = this.b.lembar.indexOf(q.s); this.pilih(q); } return; } if (n === "quit") throw new Berhenti(); if (n === "username") return "Mahasiswa"; if (n === "name") return "Microsoft Excel"; if (n === "wait" || n === "calculate" || n === "ontime") return true; if (["screenupdating", "displayalerts", "enableevents", "cutcopymode", "visible"].includes(n)) return n === "cutcopymode" ? 0 : true; if (n.toUpperCase() in B.FN) { /* Application.VLookup mengembalikan nilai galat, tidak menghentikan makro */ try { return yield* this.wsf(n, a); } catch (e) { if (e instanceof RErr && e.no === 1004) return { galat: "#N/A" }; throw e; } } if (["statusbar", "calculation", "askToUpdateLinks", "printcommunication", "version"].includes(n)) return ""; if (n === "sendkeys" || n === "calculatefull") return true; if (n === "intersect") return yield* this.fungsi("intersect", a, env); break;
        case "wsf": return yield* this.wsf(n, a);
        case "err": if (n === "number") return this.err ? this.err.no : 0; if (n === "description") return this.err ? this.err.message : ""; if (n === "clear") { this.err = null; return; } break;
        case "debug": if (n === "print") { const t = []; for (const v of a) t.push(str(yield* this.def(v))); if (this.host.cetak) this.host.cetak(t.join(" ")); return; } break;
        case "font": case "isi": case "garis": return this.gayaBaca(o, n); case "win": return true; case "diam": return n === "count" ? 0 : o;
        case "urut": if (n === "sortfields") return new Obj("kunciurut", { u: o }); if (n === "setrange") { o.r = A(0, "rng"); return true; } if (n === "apply") { if (!(o.r instanceof Rng) || !o.kunci.length) galat(1004); this.urutkan(o.r, o.kunci, o.hdr === 1); return true; } return true;
        case "kunciurut": if (n === "clear") { o.u.kunci = []; return true; } if (n === "add" || n === "add2") { const k = A(0, "key"); if (!(k instanceof Rng)) galat(1004); o.u.kunci.push([k.c1, (yield* N(this, 2, "order", 1)) === 2]); return new Obj("diam"); } if (n === "count") return o.u.kunci.length; return true;
        case "range0": galat(449);
      } galat(438);
    }
    *wsf(n, a) { const F = B.FN[n.toUpperCase()]; if (!F) galat(438); const g = []; for (const x of a) g.push(x instanceof Rng ? B.acuan(this.b, x.s, x, (s, r, c) => B.nilai(s, r, c)) : ["sum", "max", "min", "average"].includes(n) ? x : (y => y instanceof VDate ? y.n : y)(yield* this.def(x))); const nm = { vlookup: "VLookup", match: "Match", sumif: "SumIf", countif: "CountIf" }[n] || n[0].toUpperCase() + n.slice(1); try { return F(g); } catch (e) { if (e && e.galat) galat(1004, `Unable to get the ${nm} property of the WorksheetFunction class`); throw e; } }
    /* Sort: angka dulu, lalu teks, sel kosong selalu di bawah */
    urutkan(r, kunci, hdr) { const m = B.batas(r.s), a = r.r1 + (hdr ? 1 : 0), z = Math.min(r.r2, Math.max(m.r, r.r1)), c2 = Math.min(r.c2, Math.max(m.c, r.c1)), D = []; for (let i = a; i <= z; i++) { const q = []; for (let c = r.c1; c <= c2; c++) q.push(B.cel(r.s, i, c)); D.push({ q, k: kunci.map(([c]) => B.nilai(r.s, i, c)) }); } const jn = v => v === undefined || v === "" ? 3 : typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2; D.sort((x, y) => { for (let i = 0; i < kunci.length; i++) { const p = x.k[i], q = y.k[i], u = jn(p), w = jn(q); if (u === 3 || w === 3) { if (u !== w) return u - w; continue; } let d = u - w || (u === 1 ? p.toLowerCase().localeCompare(q.toLowerCase()) : p - q); if (d) return kunci[i][1] ? -d : d; } return 0; }); D.forEach((x, i) => x.q.forEach((s, j) => { const k = B.K(a + i, r.c1 + j); if (s) r.s.sel[k] = s; else delete r.s.sel[k]; })); this.ubah(); }
    isiTerus(o, d, cara) { const turun = d.r2 > o.r2 || d.r1 < o.r1 || d.c1 === o.c1 && d.c2 === o.c2, n = turun ? o.r2 - o.r1 + 1 : o.c2 - o.c1 + 1, L = turun ? [d.c1, d.c2, o.r1, o.r2, d.r2] : [d.r1, d.r2, o.c1, o.c2, d.c2]; for (let g = L[0]; g <= L[1]; g++) { const at = i => turun ? [i, g] : [g, i], nl = i => B.cel(o.s, ...at(i)), a = nl(L[2]), z = nl(L[3]), ang = a && z && typeof a.v === "number" && typeof z.v === "number" && !a.f && !z.f, lk = !ang ? null : n > 1 ? (z.v - a.v) / (n - 1) : cara === 2 || (a.g && B.isTgl(a.g.nf) && cara !== 1) ? 1 : null; for (let i = L[3] + 1; i <= L[4]; i++) { const sm = nl(L[2] + (i - L[2]) % n), k = B.K(...at(i)); if (!sm) { delete o.s.sel[k]; continue; } const q = B.klon(sm); if (q.f) { const j = L[2] + (i - L[2]) % n; q.f = B.geser(q.f, turun ? i - j : 0, turun ? 0 : i - j); } else if (lk !== null) q.v = +(z.v + lk * (i - L[3])).toPrecision(14); else if (typeof q.v === "string" && cara !== 1 && /\d+$/.test(q.v)) { const u = q.v.match(/^(.*?)(\d+)$/), v = String(+u[2] + Math.floor((i - L[2]) / n) * n); q.v = u[1] + v.padStart(u[2].length, "0"); } o.s.sel[k] = q; } } this.ubah(); }
    pilih(r) { r.s.pil = { r1: r.r1, c1: r.c1, r2: r.r2, c2: r.c2, r: r.r1, c: r.c1 }; if (this.host.ubah) this.host.ubah(); }
    tempel(t, nilaiSaja, formatSaja) { const k = this.klip; if (!k) galat(1004, "Paste method of Worksheet class failed"); const h = k.r2 - k.r1 + 1, w = k.c2 - k.c1 + 1, H = t.r2 - t.r1 + 1, W = t.c2 - t.c1 + 1, ny = H % h === 0 && H < B.MAXR ? H / h : 1, nx = W % w === 0 && W < B.MAXC ? W / w : 1; for (let y = 0; y < ny; y++) for (let x = 0; x < nx; x++) for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) { const q = k.d[i + "," + j], r = t.r1 + y * h + i, c = t.c1 + x * w + j, kk = B.K(r, c); if (formatSaja) { B.gaya(t.s, r, c, (q && q.g) || {}); continue; } if (nilaiSaja) { const lama = t.s.sel[kk]; if (q) t.s.sel[kk] = Object.assign({}, lama, { v: q.v, f: undefined }); else if (lama) { delete lama.v; delete lama.f; } continue; } if (!q) { delete t.s.sel[kk]; continue; } const z = B.klon(q); if (z.f) z.f = B.geser(z.f, r - (k.r1 + i), c - (k.c1 + j)); t.s.sel[kk] = z; } if (k.potong) { for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) { const r = k.r1 + i, c = k.c1 + j; if (!(k.s === t.s && r >= t.r1 && r < t.r1 + h && c >= t.c1 && c < t.c1 + w)) delete k.s.sel[B.K(r, c)]; } this.klip = null; } this.pilihTempel(t, h * ny, w * nx); this.ubah(); }
    pilihTempel(t, h, w) { const p = t.s.pil; if (p.r1 === t.r1 && p.c1 === t.c1) t.s.pil = { r1: t.r1, c1: t.c1, r2: t.r1 + h - 1, c2: t.c1 + w - 1, r: p.r, c: p.c }; }
    salin(r, potong) { const m = B.batas(r.s), r2 = r.r2 === B.MAXR ? Math.max(m.r, r.r1) : r.r2, c2 = r.c2 === B.MAXC ? Math.max(m.c, r.c1) : r.c2, d = {}; for (let i = r.r1; i <= r2; i++) for (let j = r.c1; j <= c2; j++) { const x = B.cel(r.s, i, j); if (x) d[(i - r.r1) + "," + (j - r.c1)] = B.klon(x); } this.klip = { s: r.s, r1: r.r1, c1: r.c1, r2, c2, d, potong }; }
    *rng(o, n, a, A, N, env, aksi) {
      switch (n) {
        case "value": case "value2": { const v = this.baca(o); return n === "value2" && v instanceof VDate ? v.n : v; } case "text": return B.tampil(B.cel(o.s, o.r1, o.c1));
        case "formula": case "formular1c1": { const x = B.cel(o.s, o.r1, o.c1); return x && x.f ? (n === "formula" ? x.f : B.keR1C1(x.f, o.r1, o.c1)) : str(this.baca(o)); }
        case "row": return o.r1; case "column": return o.c1; case "address": return B.alamatRange(o, !(a[0] === false)); case "parent": case "worksheet": return new Lbr(o.s);
        case "count": case "cellscount": return o.jns === "baris" ? o.r2 - o.r1 + 1 : o.jns === "kolom" ? o.c2 - o.c1 + 1 : (o.r2 - o.r1 + 1) * (o.c2 - o.c1 + 1);
        case "rows": case "columns": { const q = new Rng(o.s, o, n === "rows" ? "baris" : "kolom"); return a.length ? yield* this.index(q, a, env) : q; } case "cells": case "item": return this.sel(new Rng(o.s, o, "sel"), a); case "range": return this.range(o.s, a, o);
        case "offset": { const r = V.bulat(yield* N(this, 0, "rowoffset", 0)), c = V.bulat(yield* N(this, 1, "columnoffset", 0)); return this.ge(o.s, { r1: o.r1 + r, r2: o.r2 + r, c1: o.c1 + c, c2: o.c2 + c }); }
        case "resize": { const r = V.bulat(yield* N(this, 0, "rowsize", o.r2 - o.r1 + 1)), c = V.bulat(yield* N(this, 1, "columnsize", o.c2 - o.c1 + 1)); if (r < 1 || c < 1) galat(1004); return this.ge(o.s, { r1: o.r1, c1: o.c1, r2: o.r1 + r - 1, c2: o.c1 + c - 1 }); }
        case "end": { const d = ARAH[yield* N(this, 0, "direction")]; if (!d) galat(1004); const [r, c] = B.ujung(o.s, o.r1, o.c1, d); return new Rng(o.s, { r1: r, r2: r, c1: c, c2: c }); }
        case "entirerow": return new Rng(o.s, { r1: o.r1, r2: o.r2, c1: 1, c2: B.MAXC }); case "entirecolumn": return new Rng(o.s, { c1: o.c1, c2: o.c2, r1: 1, r2: B.MAXR }); case "currentregion": return new Rng(o.s, B.daerah(o.s, o.r1, o.c1));
        case "select": case "activate": if (o.s !== this.b.lembar[this.b.aktif]) galat(1004, (n === "select" ? "Select" : "Activate") + " method of Range class failed"); this.pilih(o); return true;
        case "copy": case "cut": { this.salin(o, n === "cut"); const d = A(0, "destination"); if (d instanceof Rng) { this.tempel(d); this.klip = null; } if (this.host.ubah) this.host.ubah(); return true; }
        case "pastespecial": { const p = yield* N(this, 0, "paste", -4104); if (!this.klip) galat(1004, "PasteSpecial method of Range class failed"); this.tempel(o, p === -4163, p === -4122); return true; }
        case "clearcontents": this.tiap(o, (i, j) => B.isi(o.s, i, j, undefined)); this.ubah(); return true; case "clear": this.tiap(o, (i, j) => { delete o.s.sel[B.K(i, j)]; }); this.ubah(); return true; case "clearformats": this.tiap(o, (i, j) => { const x = B.cel(o.s, i, j); if (x) delete x.g; }); this.ubah(); return true;
        case "delete": B.hapusBaris(o.s, o.r1, o.r2, o.c1, o.c2); this.ubah(); return true; case "insert": B.sisipBaris(o.s, o.r1, o.r2, o.c1, o.c2); this.ubah(); return true;
        case "interior": return new Obj("isi", { r: o }); case "font": return new Obj("font", { r: o }); case "borders": return new Obj("garis", { r: o });
        case "horizontalalignment": { const x = B.cel(o.s, o.r1, o.c1); return { kiri: -4131, tengah: -4108, kanan: -4152 }[(x && x.g && x.g.al)] || 1; } case "numberformat": { const x = B.cel(o.s, o.r1, o.c1); return (x && x.g && x.g.nf) || "General"; } case "columnwidth": return 8.43; case "hasformula": { const x = B.cel(o.s, o.r1, o.c1); return !!(x && x.f); }
        case "autofit": case "merge": case "unmerge": case "calculate": case "autofilter": case "borderaround": case "printout": case "printpreview": case "exportasfixedformat": case "clearcomments": case "show": return true; case "validation": case "formatconditions": case "comment": case "hyperlinks": case "style": case "displayformat": return new Obj("diam");
        case "specialcells": { const t = yield* N(this, 0, "type"); if (t !== 11) galat(438); const m = B.batas(o.s); return new Rng(o.s, { r1: m.r, r2: m.r, c1: m.c, c2: m.c }); } case "autofill": { const d = A(0, "destination"); if (!(d instanceof Rng) || d.r1 > o.r1 || d.c1 > o.c1 || d.r2 < o.r2 || d.c2 < o.c2) galat(1004, "AutoFill method of Range class failed"); this.isiTerus(o, d, yield* N(this, 1, "type", 0)); return true; }
        case "sort": { const K = []; for (const [i, k, u, x] of [[0, "key1", 1, "order1"], [2, "key2", 4, "order2"], [5, "key3", 6, "order3"]]) { let q = A(i, k); if (typeof q === "string") q = this.range(o.s, [q]); if (q instanceof Rng) K.push([q.c1, (yield* N(this, u, x, 1)) === 2]); } const h = yield* N(this, 7, "header", 2), t = o.r1 === o.r2 && o.c1 === o.c2 ? new Rng(o.s, B.daerah(o.s, o.r1, o.c1)) : o; this.urutkan(t, K.length ? K : [[t.c1, false]], h === 1); return true; }
        case "rowheight": return 15; case "verticalalignment": return -4107; case "wraptext": case "mergecells": case "hidden": return false;
        case "find": { const w = yield* this.def(A(0, "what")); const lk = yield* N(this, 3, "lookat", 2), t = str(w).toLowerCase(); let h = null; this.tiap(o, (i, j) => { if (h) return; const v = B.cel(o.s, i, j); if (B.kosong(v)) return; const q = B.tampil({ v: v.v }).toLowerCase(); if (lk === 1 ? q === t : q.includes(t)) h = new Rng(o.s, { r1: i, r2: i, c1: j, c2: j }); }); return h || Nothing; }
      } if (a.length && n === "_default") return this.sel(o, a); galat(438);
    }
    gayaBaca(o, n) { const x = B.cel(o.r.s, o.r.r1, o.r.c1), g = (x && x.g) || {}; if (o.j === "isi") { if (n === "color") return keBgr(g.bg || "#ffffff"); if (n === "colorindex") return g.bg ? 0 : -4142; if (n === "pattern") return g.bg ? 1 : -4142; } if (o.j === "font") { if (n === "bold") return !!g.b; if (n === "italic") return !!g.i; if (n === "underline") return g.u ? 2 : -4142; if (n === "color") return keBgr(g.fg || "#000000"); if (n === "size") return g.fs || 11; if (n === "name") return "Calibri"; } if (o.j === "garis") return n === "linestyle" ? (g.bd ? 1 : -4142) : 2; galat(438); }
    *set(o, n, v, env) {
      if (o === undefined || o === null || typeof o !== "object" || o instanceof VDate) galat(424); if (o === Nothing) galat(91);
      const gy = (r, g) => { this.tiap(r, (i, j) => B.gaya(r.s, i, j, g)); if (this.host.ubah) this.host.ubah(); };
      if (o instanceof Rng) {
        switch (n) {
          case "value": case "value2": this.isiR(o, v); return; case "formula": case "formulalocal": { const f = str(v); this.tiap(o, (i, j) => B.isi(o.s, i, j, f[0] === "=" ? B.geser(f, i - o.r1, j - o.c1) : v)); this.ubah(); return; } case "formular1c1": { const f = str(v); this.tiap(o, (i, j) => B.isi(o.s, i, j, f[0] === "=" ? B.dariR1C1(f, i, j) : v)); this.ubah(); return; }
          case "numberformat": gy(o, { nf: str(v) === "General" ? null : str(v) }); return; case "horizontalalignment": gy(o, { al: { "-4131": "kiri", "-4108": "tengah", "-4152": "kanan" }[v] || null }); return; case "columnwidth": for (let c = o.c1; c <= Math.min(o.c2, o.c1 + 50); c++) o.s.lebar[c] = Math.round(num(v) * 7 + 5); this.ubah(); return; case "style": { const t = str(v).toLowerCase(), f = /^comma/.test(t) ? "#,##0" : /^percent/.test(t) ? "0%" : null; if (f) gy(o, { nf: f }); return; } case "verticalalignment": case "wraptext": case "rowheight": case "hidden": case "mergecells": case "locked": case "orientation": case "addindent": case "indentlevel": case "shrinktofit": case "readingorder": case "formulahidden": case "name": return;
          case "text": case "row": case "column": case "count": case "address": galat(n === "text" ? 424 : 450);
        } galat(438);
      }
      if (o instanceof Obj) {
        if (o.j === "isi") { if (n === "color") { gy(o.r, { bg: bgr(num(v)) }); return; } if (n === "colorindex") { gy(o.r, { bg: num(v) < 1 ? null : bgr(WARNA(num(v))) }); return; } if (n === "pattern") { if (num(v) === -4142) gy(o.r, { bg: null }); return; } return; }
        if (o.j === "font") { if (n === "bold" || n === "italic") { gy(o.r, { [n[0]]: bool(v) }); return; } if (n === "underline") { gy(o.r, { u: num(v) !== -4142 && !!num(v) }); return; } if (n === "color") { gy(o.r, { fg: bgr(num(v)) }); return; } if (n === "colorindex") { gy(o.r, { fg: bgr(WARNA(num(v))) }); return; } if (n === "size") { gy(o.r, { fs: num(v) }); return; } return; }
        if (o.j === "garis") { if (n === "linestyle" || n === "weight") gy(o.r, { bd: num(v) !== -4142 }); return; }
        if (o.j === "app") { if (n === "cutcopymode") { this.klip = null; if (this.host.ubah) this.host.ubah(); } return; } if (o.j === "urut") { if (n === "header") o.hdr = num(v); return; } if (["win", "buku", "diam", "kunciurut"].includes(o.j)) return; galat(438);
      }
      if (o instanceof Lbr) { if (n === "name") { const t = str(v); if (!t || t.length > 31 || this.b.lembar.some(s => s !== o.s && s.nama.toLowerCase() === t.toLowerCase())) galat(1004, "That name is already taken. Try a different one."); const m = this.py.mods.find(m => m.sheet === o.s.nama); if (m) m.sheet = t; o.s.nama = t; this.ubah(); return; } if (n === "visible") { o.s.sembunyi = !num(v); this.ubah(); return; } if (["autofiltermode", "displaypagebreaks", "enableselection", "scrollarea", "standardwidth"].includes(n)) return; galat(438); }
      if (o instanceof Form) { if (o.per[n]) { yield* this.setDef(o.per[n], v, env); return; } if (n === "caption") { o.cap = str(v); this.segar(o); return; } if (n === "backcolor") { o.bg = bgr(num(v)); this.segar(o); return; } if (["width", "height", "left", "top", "tag"].includes(n)) return; galat(438); }
      if (o instanceof Ktl) { yield* this.setK(o, n, v, env); return; } galat(438);
    }
    /* ---------- UserForm dan kontrol ---------- */
    segar(f) { if (this.host.segar) this.host.segar(f); }
    nilK(c) { if (c.t === "Label" || c.t === "CommandButton" || c.t === "Frame") return c.t === "CommandButton" ? false : c.cap; return c.v; }
    *siapForm(f) { if (f.mulai) return; f.mulai = true; f.k.forEach(c => { if (c.d.rs) { const q = B.bacaRange(c.d.rs); if (q) { const s = q.s ? this.b.lembar.find(z => z.nama.toLowerCase() === q.s.toLowerCase()) : this.b.lembar[this.b.aktif]; c.items = []; if (s) for (let r = q.r1; r <= Math.min(q.r2, q.r1 + 500); r++) { const v = B.nilai(s, r, q.c1); if (v !== undefined || q.r2 !== B.MAXR) c.items.push(str(v)); } } } }); yield* this.kejadian(f, "UserForm", "Initialize"); }
    *tampil(f) { if (f.buka) galat(400, "Form already displayed; can't show modally"); yield* this.siapForm(f); if (f.bekas) return; f.buka = true; const lk = this.langkah; const tunggu = this.host.form ? this.host.form(f) : Promise.resolve(); yield* this.kejadian(f, "UserForm", "Activate"); if (f.buka) yield () => tunggu; this.langkah = lk; }
    *tutup(f, mode) { if (f.bekas) return; if (f.mulai) { const c = { v: 0, ty: "V" }, p = this.kompil(f.mod).procs.userform_queryclose; if (p) { yield* this.panggil(p, f.mod, [{ v: 0, ktk: Object.assign(c, { ty: p.par[0] ? p.par[0].ty : "V" }) }, { v: mode }].slice(0, p.par.length), f); if (bool(c.v)) return; } yield* this.kejadian(f, "UserForm", "Terminate"); } f.bekas = true; f.buka = false; if (this.host.tutupForm) this.host.tutupForm(f); }
    *ktl(c, n, a, A, env) {
      const L = c.t === "ComboBox" || c.t === "ListBox";
      switch (n) {
        case "value": return this.nilK(c); case "text": if (c.t === "TextBox" || L) return c.v; break; case "caption": if (c.t === "TextBox" || L) break; return c.cap; case "name": return c.n; case "enabled": return c.en; case "visible": return c.vis; case "locked": return c.lock; case "backcolor": return keBgr(c.bg || "#f0f0f0"); case "forecolor": return keBgr(c.fg || "#000000"); case "tag": return c.tag || ""; case "passwordchar": return c.pc; case "tabindex": return c.inst.k.indexOf(c); case "left": return c.d.x; case "top": return c.d.y; case "width": return c.d.w; case "height": return c.d.h; case "font": return new Obj("fk", {}); case "parent": return c.inst;
        case "setfocus": c.inst.fokus = c; if (this.host.fokus) this.host.fokus(c); return;
      }
      if (L) switch (n) {
        case "additem": { const v = str(yield* this.def(A(0, "pvargitem"))), i = A(1, "pvargindex"); if (c.d.rs) galat(70, "Permission denied"); if (i === undefined) c.items.push(v); else c.items.splice(num(i), 0, v); this.segar(c.inst); return; }
        case "removeitem": c.items.splice(num(yield* this.def(a[0])), 1); this.segar(c.inst); return; case "clear": c.items = []; if (c.t === "ListBox") { c.v = undefined; c.idx = -1; } else { c.idx = -1; if (c.v !== "") { c.v = ""; yield* this.kejadian(c.inst, c.n, "Change"); } } this.segar(c.inst); return;
        case "listcount": return c.items.length; case "listindex": return c.idx; case "list": { if (!a.length) return dariArray(c.items); const i = V.bulat(num(yield* this.def(a[0]))); if (!(i in c.items)) galat(381); return c.items[i]; } case "rowsource": return c.d.rs || ""; case "column": return c.items[a[1] === undefined ? c.idx : num(a[1])]; case "dropdown": return;
      }
      galat(438);
    }
    *setK(c, n, v, env) {
      const L = c.t === "ComboBox" || c.t === "ListBox"; if (v instanceof Rng || v instanceof Ktl) v = yield* this.def(v);
      switch (n) {
        case "value": case "text": {
          if (c.t === "Label" || c.t === "Frame" || (c.t === "CommandButton")) { if (c.t === "CommandButton" && n === "value") { if (bool(v)) yield* this.kejadian(c.inst, c.n, "Click"); return; } galat(438); }
          if (c.t === "CheckBox" || c.t === "OptionButton") { yield* this.ganti(c, bool(v)); return; } yield* this.ganti(c, str(v)); return;
        }
        case "caption": if (c.t === "TextBox" || L) galat(438); c.cap = str(v); this.segar(c.inst); return; case "enabled": c.en = bool(v); this.segar(c.inst); return; case "visible": c.vis = bool(v); this.segar(c.inst); return; case "locked": c.lock = bool(v); return; case "backcolor": c.bg = bgr(num(v)); this.segar(c.inst); return; case "forecolor": c.fg = bgr(num(v)); this.segar(c.inst); return; case "passwordchar": c.pc = str(v).slice(0, 1); this.segar(c.inst); return; case "tag": c.tag = str(v); return; case "left": case "top": case "width": case "height": case "tabindex": case "tabstop": case "maxlength": case "style": case "columncount": case "matchrequired": return;
      }
      if (L && n === "listindex") { const i = V.bulat(num(v)); if (i < -1 || i >= c.items.length) galat(380, "Could not set the ListIndex property. Invalid property value."); yield* this.ganti(c, i < 0 ? "" : c.items[i], i); return; }
      if (L && n === "rowsource") { c.d = Object.assign({}, c.d, { rs: str(v) }); const q = B.bacaRange(str(v)); if (!q) { if (str(v) !== "") galat(380, "Could not set the RowSource property. Invalid property value."); c.items = []; } else { const s = q.s ? this.b.lembar.find(z => z.nama.toLowerCase() === q.s.toLowerCase()) : this.b.lembar[this.b.aktif]; if (!s) galat(380, "Could not set the RowSource property. Invalid property value."); c.items = []; const mx = q.r2 === B.MAXR ? B.batas(s).r : q.r2; for (let r = q.r1; r <= mx; r++) c.items.push(str(B.nilai(s, r, q.c1))); } this.segar(c.inst); return; }
      if (L && n === "list") { c.items = v instanceof Larik ? this.anggota(v.dims.length > 1 ? dariArray([...Array(v.dims[0][1])].map((_, i) => v.ambil([i + 1, 1]))) : v).map(str) : []; this.segar(c.inst); return; }
      galat(438);
    }
    *ganti(c, v, ix) { const lama = c.v; if (lama === v && ix === undefined) return; if (c.t === "OptionButton" && v) for (const q of c.inst.k) if (q !== c && q.t === "OptionButton" && q.v) { q.v = false; yield* this.kejadian(c.inst, q.n, "Change"); } c.v = v; if (c.t === "ComboBox" || c.t === "ListBox") c.idx = ix !== undefined ? ix : c.items.indexOf(v); this.segar(c.inst); if (lama !== v) { yield* this.kejadian(c.inst, c.n, "Change"); if ((c.t === "ComboBox" || c.t === "ListBox") && c.idx >= 0 || c.t === "CheckBox" || (c.t === "OptionButton" && v)) yield* this.kejadian(c.inst, c.n, "Click"); } }

    /* ---------- fungsi bawaan ---------- */
    *fungsi(n, a, env, mentah) {
      const g = []; for (const x of a) g.push(n === "typename" || n === "isobject" || n === "intersect" || n === "ubound" || n === "lbound" ? x : x === undefined ? undefined : yield* this.def(x)); const nm = a.nm || {}; for (const k in nm) nm[k] = yield* this.def(nm[k]);
      const w = k => { if (g.length < k) throw Object.assign(new CErr("Argument not optional", this.pos.l), { mod: env.m.nama }); }, x = g[0];
      const tgl = v => { if (v instanceof VDate) return v.n; if (typeof v === "string") { const d = V.bacaTanggal(v); if (d === null) galat(13); return d; } return num(v); };
      switch (n) {
        case "msgbox": { const p = x !== undefined ? x : nm.prompt; if (p === undefined && !g.length && !("prompt" in nm)) w(1); const btn = g[1] !== undefined ? g[1] : nm.buttons, t = g[2] !== undefined ? g[2] : nm.title; const b = btn === undefined ? 0 : num(btn), ps = str(p), tt = t === undefined ? "Microsoft Excel" : str(t); return yield () => this.host.pesan(ps, b, tt); }
        case "inputbox": { const p = x !== undefined ? x : nm.prompt; if (p === undefined) w(1); const t = g[1] !== undefined ? g[1] : nm.title, d = g[2] !== undefined ? g[2] : nm.default; const r = yield () => this.host.input(str(p), t === undefined ? "Microsoft Excel" : str(t), d === undefined ? "" : str(d)); return r === null && !mentah ? "" : r; }
        case "val": { w(1); const m = str(x).replace(/\s/g, "").match(/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?/i); return m ? parseFloat(m[0]) : 0; }
        case "str": w(1); { const v = num(x); return (v >= 0 ? " " : "") + str(v); } case "cstr": w(1); return str(x); case "cint": w(1); return V.keTipe(x, "I"); case "clng": w(1); return V.keTipe(x, "L"); case "cdbl": case "csng": case "ccur": w(1); return num(x); case "cdate": w(1); return new VDate(tgl(x)); case "cbool": w(1); return bool(x); case "cvar": return x;
        case "trim": w(1); return str(x).replace(/^ +| +$/g, ""); case "ltrim": return str(x).replace(/^ +/, ""); case "rtrim": return str(x).replace(/ +$/, ""); case "ucase": w(1); return str(x).toUpperCase(); case "lcase": w(1); return str(x).toLowerCase(); case "len": w(1); return str(x).length;
        case "left": w(2); if (num(g[1]) < 0) galat(5); return str(x).slice(0, num(g[1])); case "right": w(2); if (num(g[1]) < 0) galat(5); return num(g[1]) ? str(x).slice(-num(g[1])) : ""; case "mid": w(2); if (num(g[1]) < 1) galat(5); return str(x).substr(num(g[1]) - 1, g[2] === undefined ? undefined : num(g[2]));
        case "instr": { let s = 1, p = g; if (typeof g[0] === "number") { s = g[0]; p = g.slice(1); } const ci = num(p[2] || 0) === 1, h = str(p[0]), q = str(p[1]); return (ci ? h.toLowerCase() : h).indexOf(ci ? q.toLowerCase() : q, s - 1) + 1; } case "instrrev": return str(x).lastIndexOf(str(g[1])) + 1; case "replace": w(3); return str(x).split(str(g[1])).join(str(g[2])); case "strreverse": return [...str(x)].reverse().join(""); case "strcomp": { const p = num(g[2] || 0) ? str(x).toLowerCase() : str(x), q = num(g[2] || 0) ? str(g[1]).toLowerCase() : str(g[1]); return p < q ? -1 : p > q ? 1 : 0; }
        case "format": w(1); return V.format(x, g[1] === undefined ? undefined : str(g[1])); case "formatnumber": { const d = g[1] === undefined ? 2 : num(g[1]); return V.format(num(x), "#,##0" + (d ? "." + "0".repeat(d) : "")); } case "formatcurrency": return "Rp" + V.format(num(x), "#,##0.00"); case "formatdatetime": return V.format(x, "dd/mm/yyyy");
        case "date": return new VDate(Math.floor(V.sekarang())); case "now": return new VDate(V.sekarang()); case "time": return new VDate(V.sekarang() % 1); case "timer": return Math.round((V.sekarang() % 1) * 86400);
        case "day": return V.dariSerial(tgl(x)).d; case "month": return V.dariSerial(tgl(x)).m; case "year": return V.dariSerial(tgl(x)).y; case "hour": return V.dariSerial(tgl(x)).h; case "minute": return V.dariSerial(tgl(x)).i; case "second": return V.dariSerial(tgl(x)).s; case "weekday": return V.dariSerial(tgl(x)).w + 1; case "monthname": return ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"][num(x) - 1];
        case "datevalue": return new VDate(Math.floor(tgl(x))); case "timevalue": return new VDate(tgl(x) % 1); case "dateserial": return new VDate(V.keSerial(num(x), num(g[1]), num(g[2]))); case "timeserial": return new VDate((num(x) * 3600 + num(g[1]) * 60 + num(g[2])) / 86400);
        case "datediff": { const p = tgl(g[1]), q = tgl(g[2]), k = str(x); const u = V.dariSerial(p), z = V.dariSerial(q); return k === "d" ? Math.floor(q) - Math.floor(p) : k === "h" ? Math.floor(q * 24 + 1e-6) - Math.floor(p * 24 + 1e-6) : k === "n" ? Math.floor(q * 1440 + 1e-6) - Math.floor(p * 1440 + 1e-6) : k === "s" ? Math.round((q - p) * 86400) : k === "m" ? (z.y - u.y) * 12 + z.m - u.m : z.y - u.y; } case "dateadd": { const k = str(x), q = num(g[1]), p = tgl(g[2]); if (k === "d") return new VDate(p + q); if (k === "h") return new VDate(p + q / 24); if (k === "n") return new VDate(p + q / 1440); const u = V.dariSerial(p); return new VDate(V.keSerial(u.y + (k === "yyyy" ? q : 0), u.m + (k === "m" ? q : 0), u.d) + p % 1); }
        case "isnumeric": w(1); return typeof x === "number" || typeof x === "boolean" || x === undefined || (typeof x === "string" && V.angkaTeks(x) !== null); case "isempty": return x === undefined; case "isdate": return x instanceof VDate || (typeof x === "string" && V.bacaTanggal(x) !== null); case "isnull": return false; case "iserror": return !!(x && x.galat); case "isobject": return !!x && typeof x === "object";
        case "abs": w(1); return Math.abs(num(x)); case "int": w(1); return Math.floor(num(x)); case "fix": return Math.trunc(num(x)); case "sqr": if (num(x) < 0) galat(5); return Math.sqrt(num(x)); case "sgn": return Math.sign(num(x)); case "round": { const p = 10 ** num(g[1] || 0); return V.bulat(+(num(x) * p).toPrecision(14)) / p; } case "rnd": return Math.random(); case "randomize": case "doevents": case "beep": return;
        case "chr": return num(x) === 13 || num(x) === 10 ? "\n" : String.fromCharCode(num(x)); case "asc": if (!str(x)) galat(5); return str(x).charCodeAt(0); case "space": return " ".repeat(num(x)); case "string": return str(g[1]).slice(0, 1).repeat(num(x)); case "rgb": return num(x) | num(g[1]) << 8 | num(g[2]) << 16; case "choose": return g[num(x)];
        case "typename": { if (x instanceof Rng) return "Range"; if (x instanceof Lbr) return "Worksheet"; if (x instanceof Ktl) return x.t; if (x instanceof Form) return x.nama; if (x === undefined) return "Empty"; if (x instanceof VDate) return "Date"; if (x === Nothing) return "Nothing"; if (typeof x === "number") return "Double"; if (typeof x === "string") return "String"; return typeof x === "boolean" ? "Boolean" : "Object"; }
        case "array": return dariArray(g); case "ubound": if (!(x instanceof Larik)) galat(13); return x.dims[(g[1] ? num(g[1]) : 1) - 1][1]; case "lbound": if (!(x instanceof Larik)) galat(13); return x.dims[(g[1] ? num(g[1]) : 1) - 1][0]; case "split": return dariArray(str(x) === "" ? [] : str(x).split(g[1] === undefined ? " " : str(g[1]))); case "join": return this.anggota(x).map(str).join(g[1] === undefined ? " " : str(g[1]));
        case "environ": return ""; case "intersect": { let q = null; for (const z of g) { if (!(z instanceof Rng)) galat(13); if (q && q.s !== z.s) return Nothing; q = q ? new Rng(z.s, { r1: Math.max(q.r1, z.r1), r2: Math.min(q.r2, z.r2), c1: Math.max(q.c1, z.c1), c2: Math.min(q.c2, z.c2) }) : z; if (q.r1 > q.r2 || q.c1 > q.c2) return Nothing; } return q || Nothing; }
      } galat(438);
    }
  }
  return { Mesin, Rng, Lbr, Ktl, Form, Larik, KONST, bgr, keBgr, FUNGSI, OBJEK };
})();
if (typeof module !== "undefined") module.exports = JALAN;

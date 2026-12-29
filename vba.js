/* Penerjemah VBA kecil: lexer, parser, dan pelaksana. Dipakai oleh Excel tiruan.
   Pelaksananya generator: setiap yield adalah hal yang harus ditunggu (kotak pesan, form, langkah F8). */
var VBA = (function () {
  "use strict";
  const PESAN = { 5: "Invalid procedure call or argument", 6: "Overflow", 9: "Subscript out of range", 11: "Division by zero", 13: "Type mismatch", 91: "Object variable or With block variable not set", 94: "Invalid use of Null", 381: "Could not get the List property. Invalid property array index.", 424: "Object required", 438: "Object doesn't support this property or method", 448: "Named argument not found", 449: "Argument not optional", 450: "Wrong number of arguments or invalid property assignment", 1004: "Application-defined or object-defined error" };
  class CErr extends Error { constructor(m, l) { super(m); this.kind = "compile"; this.l = l; } }
  class RErr extends Error { constructor(no, m) { super(m || PESAN[no] || "Error"); this.kind = "run"; this.no = no; } }
  class Berhenti extends Error { constructor() { super("berhenti"); this.kind = "stop"; } }
  class VDate { constructor(n) { this.n = n; } }
  const Nothing = { nothing: true };

  /* ---------- tanggal ---------- */
  const DASAR = Date.UTC(1899, 11, 30), HARI = 86400000;
  const keSerial = (y, m, d, h = 0, i = 0, s = 0) => (Date.UTC(y, m - 1, d) - DASAR) / HARI + (h * 3600 + i * 60 + s) / 86400;
  const dariSerial = n => { let hr = Math.floor(n + 1e-9), dt = Math.round((n - hr) * 86400); if (dt >= 86400) { hr++; dt = 0; } if (dt < 0) dt = 0; const t = new Date(DASAR + hr * HARI); return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate(), w: t.getUTCDay(), h: dt / 3600 | 0, i: (dt / 60 | 0) % 60, s: dt % 60 }; };
  const dua = n => String(n).padStart(2, "0");
  function sekarang() { const t = new Date(); return keSerial(t.getFullYear(), t.getMonth() + 1, t.getDate(), t.getHours(), t.getMinutes(), t.getSeconds()); }
  function bacaTanggal(s) {
    s = String(s).trim(); let m, tgl = 0, jam = 0, ada = false;
    const j = s.match(/(?:^|\s)(\d{1,2})[:.](\d{2})(?:[:.](\d{2}))?\s*(am|pm)?$/i);
    if (j && s.includes(":")) { let h = +j[1]; if (j[4]) { h = h % 12 + (/pm/i.test(j[4]) ? 12 : 0); } if (h > 23 || +j[2] > 59 || +(j[3] || 0) > 59) return null; jam = (h * 3600 + j[2] * 60 + +(j[3] || 0)) / 86400; s = s.slice(0, j.index).trim(); ada = true; if (!s) return jam; }
    if ((m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2}|\d{4})$/))) { let [d, b, y] = [+m[1], +m[2], +m[3]]; if (y < 100) y += 2000; if (b > 12 && d <= 12) [d, b] = [b, d]; if (b < 1 || b > 12 || d < 1 || d > new Date(y, b, 0).getDate()) return null; tgl = keSerial(y, b, d); return tgl + jam; }
    if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/))) { if (+m[2] < 1 || +m[2] > 12 || +m[3] < 1 || +m[3] > 31) return null; return keSerial(+m[1], +m[2], +m[3]) + jam; }
    if ((m = s.match(/^(\d{1,2})[\s\-]([a-z]{3,9})[\s\-](\d{2,4})$/i))) { const b = ["jan", "feb", "mar", "apr", "mei", "jun", "jul", "agu", "sep", "okt", "nov", "des"].indexOf(m[2].slice(0, 3).toLowerCase()), e = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"].indexOf(m[2].slice(0, 3).toLowerCase()), k = b >= 0 ? b : e; if (k < 0) return null; return keSerial(+m[3] < 100 ? 2000 + +m[3] : +m[3], k + 1, +m[1]) + jam; }
    return null;
  }
  const teksTanggal = n => { const t = dariSerial(n), a = `${dua(t.d)}/${dua(t.m)}/${t.y}`, b = `${dua(t.h)}:${dua(t.i)}:${dua(t.s)}`; return n < 1 && n > 0 ? b : (t.h || t.i || t.s ? a + " " + b : a); };

  /* ---------- lexer ---------- */
  function lex(src) {
    const out = [], L = src.split("\n"); let sambung = false;
    L.forEach((s, i) => {
      const l = i + 1; let p = 0, awal = out.length; s = s.replace(/\r$/, "");
      const cont = /(^|\s)_\s*$/.test(s) && !/^[^"']*'/.test(s); if (cont) s = s.replace(/_\s*$/, "");
      while (p < s.length) {
        const c = s[p]; let sp = p === 0 || /\s/.test(s[p - 1]);
        if (/\s/.test(c)) { p++; continue; }
        if (c === "'") { break; }
        let m, sisa = s.slice(p);
        if ((m = sisa.match(/^rem(\s|$)/i)) && (out.length === awal || out[out.length - 1].v === ":")) break;
        if (c === '"') { let q = p + 1, t = ""; for (;;) { if (q >= s.length) break; if (s[q] === '"') { if (s[q + 1] === '"') { t += '"'; q += 2; continue; } q++; break; } t += s[q++]; } out.push({ t: "str", v: t, l, c: p, sp, e: q }); p = q; continue; }
        if ((m = sisa.match(/^#([^#]+)#/))) { const d = bacaTanggal(m[1].replace(/^(\d+)\/(\d+)\//, "$2/$1/")); out.push({ t: "date", v: d, l, c: p, sp, e: p + m[0].length }); p += m[0].length; continue; }
        if ((m = sisa.match(/^&H([0-9a-f]+)&?/i))) { out.push({ t: "num", v: parseInt(m[1], 16), l, c: p, sp, e: p + m[0].length }); p += m[0].length; continue; }
        if ((m = sisa.match(/^(\d+\.?\d*|\.\d+)(e[-+]?\d+)?[#!@&%]?/i)) && !(c === "." && !/\d/.test(s[p + 1] || ""))) { let v = m[0]; if (/&$/.test(v)) v = v.slice(0, -1); out.push({ t: "num", v: parseFloat(v), l, c: p, sp, e: p + v.length }); p += v.length; continue; }
        if ((m = sisa.match(/^[a-z][a-z0-9_]*(?:[$%]|&(?=\s*(?:$|[,:=)\n]|as\b)))?/i))) { out.push({ t: "id", v: m[0].replace(/[$%&]$/, ""), k: m[0].replace(/[$%&]$/, "").toLowerCase(), l, c: p, sp, e: p + m[0].length }); p += m[0].length; continue; }
        if ((m = sisa.match(/^\[([^\]]+)\]/))) { out.push({ t: "brk", v: m[1], l, c: p, sp, e: p + m[0].length }); p += m[0].length; continue; }
        if ((m = sisa.match(/^(:=|<>|<=|>=|=<|=>|[-+*\/\\^&=<>(),.:;!])/))) { let v = m[0]; if (v === "=<") v = "<="; if (v === "=>") v = ">="; out.push({ t: "op", v, l, c: p, sp, e: p + m[0].length }); p += m[0].length; continue; }
        out.push({ t: "bad", v: c, l, c: p, sp, e: p + 1 }); p++;
      }
      if (!cont) out.push({ t: "nl", v: "\n", l, c: s.length, sp: true, e: s.length });
    });
    out.push({ t: "eof", v: "", l: L.length, c: 0, sp: true, e: 0 });
    return out;
  }

  /* ---------- parser ---------- */
  const TIPE = { integer: "I", long: "L", byte: "I", longlong: "L", double: "D", single: "D", currency: "D", string: "S", boolean: "B", date: "T", variant: "V", returnboolean: "V", returninteger: "V", returnstring: "V" };
  const PENUTUP = { "end if": "End If without block If", loop: "Loop without Do", next: "Next without For", wend: "Wend without While", else: "Else without If", elseif: "Else without If", case: "Case without Select Case", "end select": "End Select without Select Case", "end with": "End With without With" };
  const BUKA = { if: "Block If without End If", do: "Do without Loop", for: "For without Next", select: "Select Case without End Select", with: "Expected End With", while: "While without Wend", sub: "Expected End Sub", function: "Expected End Function" };
  const KATA = new Set("and as byref byval call case const dim do each else elseif end exit for function get goto if in is let like loop mod new next not on option optional or preserve private public redim rem resume select set static step stop sub then to until wend while with xor".split(" "));
  class P {
    constructor(t) { this.t = t; this.p = 0; }
    get n() { return this.t[this.p]; }
    at(i) { return this.t[Math.min(this.p + i, this.t.length - 1)]; }
    k(w) { const x = this.n; return x.t === "id" && x.k === w; }
    op(v) { const x = this.n; return x.t === "op" && x.v === v; }
    ambil(w) { if (this.k(w)) { this.p++; return true; } return false; }
    ambilOp(v) { if (this.op(v)) { this.p++; return true; } return false; }
    gagal(m, x) { throw new CErr(m, (x || this.n).l); }
    akhir() { const x = this.n; return x.t === "nl" || x.t === "eof" || (x.t === "op" && x.v === ":"); }
    nama(apa) { const x = this.n; if (x.t !== "id" || KATA.has(x.k)) this.gagal("Expected: " + (apa || "identifier")); this.p++; return x; }
    lewat() { while (this.n.t === "nl" || this.op(":")) this.p++; }

    modul() {
      const M = { explicit: false, procs: {}, vars: [], daftar: [] };
      this.lewat();
      while (this.n.t !== "eof") {
        const x = this.n; let priv = false;
        if (this.ambil("option")) { if (this.k("explicit")) M.explicit = true; while (!this.akhir()) this.p++; }
        else if (x.t === "id" && x.k === "attribute") { while (!this.akhir()) this.p++; }
        else {
          const m0 = this.p; let mod = false;
          while (this.k("private") || this.k("public") || this.k("static") || this.k("friend")) { if (this.k("private")) priv = true; this.p++; mod = true; }
          if (this.k("sub") || this.k("function")) { const pr = this.proc(priv); if (M.procs[pr.n]) throw new CErr("Ambiguous name detected: " + pr.nama, pr.l); M.procs[pr.n] = pr; M.daftar.push(pr); }
          else if (this.k("dim") || this.k("const") || mod) { if (!this.k("dim") && !this.k("const") && mod) { this.p = m0 + 1; M.vars.push(this.dim(this.at(-1).l)); } else M.vars.push(this.stmt("sub")); }
          else if (x.t === "id" && x.k === "end") this.gagal("Only comments may appear after End Sub, End Function, or End Property");
          else if (x.t === "bad") this.gagal("Syntax error"); else this.gagal("Invalid outside procedure");
        }
        if (!this.akhir()) this.gagal("Expected: end of statement"); this.lewat();
      }
      return M;
    }
    proc(priv) {
      const x = this.n, fn = this.k("function"); this.p++;
      const nm = this.nama(), pr = { nama: nm.v, n: nm.k, fn, priv, l: x.l, par: [], isi: [] };
      if (this.ambilOp("(")) {
        while (!this.op(")")) {
          let opt = false, ref = true; while (this.k("optional") || this.k("byval") || this.k("byref")) { if (this.k("optional")) opt = true; if (this.k("byval")) ref = false; this.p++; }
          const v = this.nama(); if (this.ambilOp("(")) { if (!this.ambilOp(")")) this.gagal("Expected: )"); }
          const q = { n: v.k, nama: v.v, opt, ref, ty: "V" }; if (this.ambil("as")) q.ty = this.tipe(); if (this.ambilOp("=")) q.def = this.expr(); pr.par.push(q);
          if (!this.ambilOp(",")) break;
        }
        if (!this.ambilOp(")")) this.gagal("Expected: )");
      }
      if (this.ambil("as")) pr.ty = this.tipe();
      if (!this.akhir()) this.gagal("Expected: end of statement");
      pr.isi = this.blok(fn ? "function" : "sub", fn ? ["end function"] : ["end sub"]); pr.le = this.n.l; this.p += 2;
      return pr;
    }
    tipe() { this.ambil("new"); let a = this.n; if (a.t !== "id") this.gagal("Expected: New or type name"); this.p++; while (this.op(".")) { this.p++; a = this.n; this.p++; } if (this.ambilOp("*")) this.p++; return TIPE[a.k] || "O:" + a.k; }
    kunci() { const x = this.n; if (x.t !== "id") return x.t === "eof" ? "eof" : ""; if (x.k === "end") { const y = this.at(1); if (y.t === "id" && ["if", "sub", "function", "select", "with"].includes(y.k)) return "end " + y.k; return "end"; } return x.k; }
    blok(ctx, stop) {
      const out = [];
      for (;;) {
        this.lewat(); const k = this.kunci();
        if (stop.includes(k)) return out;
        if (k === "eof" || k === "end sub" || k === "end function" || ((k === "sub" || k === "function" || k === "private" || k === "public") && this.n.t === "id")) this.gagal(ctx === "sub" || ctx === "function" ? BUKA[ctx] : BUKA[ctx]);
        if (PENUTUP[k]) this.gagal(PENUTUP[k]);
        const s = this.stmt(ctx); if (s) out.push(s);
        if (!this.akhir()) this.gagal(this.n.t === "bad" ? "Syntax error" : "Expected: end of statement");
      }
    }
    dim(l) {
      const d = [];
      do { const v = this.nama(), q = { n: v.k, nama: v.v, ty: "V" }; if (this.ambilOp("(")) { q.arr = []; while (!this.op(")")) { let a = this.expr(), b = null; if (this.ambil("to")) b = this.expr(); q.arr.push([b ? a : null, b || a]); if (!this.ambilOp(",")) break; } if (!this.ambilOp(")")) this.gagal("Expected: )"); } if (this.ambil("as")) { q.baru = this.k("new"); q.ty = this.tipe(); } d.push(q); } while (this.ambilOp(","));
      return { k: "dim", d, l };
    }
    stmt(ctx) {
      const x = this.n, l = x.l;
      if (x.t === "bad") this.gagal("Syntax error");
      if (x.t === "num") this.gagal("Expected: end of statement");
      if (x.t === "id") {
        if (this.at(1).t === "op" && this.at(1).v === ":" && !KATA.has(x.k) && this.at(1).l === l && (this.p === 0 || this.at(-1).t === "nl")) { this.p++; return { k: "label", n: x.k, l }; }
        switch (x.k) {
          case "dim": case "static": this.p++; return this.dim(l);
          case "redim": { this.p++; const pr = this.ambil("preserve"); const d = this.dim(l); d.k = "redim"; d.pr = pr; return d; }
          case "const": { this.p++; const v = this.nama(); let ty = "V"; if (this.ambil("as")) ty = this.tipe(); if (!this.ambilOp("=")) this.gagal("Expected: ="); return { k: "const", n: v.k, nama: v.v, ty, v: this.expr(), l }; }
          case "set": { this.p++; const a = this.post(); if (!this.ambilOp("=")) this.gagal("Expected: ="); return { k: "set", a, v: this.expr(), l }; }
          case "let": this.p++; return this.stmt(ctx);
          case "call": { this.p++; const f = this.post(); return { k: "do", f: f.k === "call" ? f.f : f, a: f.k === "call" ? f.a : [], l }; }
          case "if": return this.jika(l);
          case "select": {
            this.p++; if (!this.ambil("case")) this.gagal("Expected: Case"); const v = this.expr(), cs = []; if (!this.akhir()) this.gagal("Expected: end of statement"); this.lewat();
            while (this.k("case")) {
              const cl = this.n.l; this.p++; let c = null;
              if (!this.ambil("else")) { c = []; do { if (this.ambil("is")) { const o = this.n; if (o.t !== "op" || !["=", "<>", "<", ">", "<=", ">="].includes(o.v)) this.gagal("Expected: relational operator"); this.p++; c.push({ o: o.v, a: this.expr() }); } else { const a = this.expr(); if (this.ambil("to")) c.push({ o: "to", a, b: this.expr() }); else c.push({ o: "=", a }); } } while (this.ambilOp(",")); }
              if (!this.akhir()) this.gagal("Expected: end of statement");
              cs.push({ c, l: cl, b: this.blok("select", ["case", "end select"]) });
            }
            if (this.kunci() !== "end select") { const k = this.kunci(); if (["eof", "end sub", "end function"].includes(k)) this.gagal(BUKA.select); this.gagal("Statements and labels invalid between Select Case and first Case"); }
            this.p += 2; return { k: "select", v, cs, l };
          }
          case "for": {
            this.p++;
            if (this.ambil("each")) { const v = this.nama(); if (!this.ambil("in")) this.gagal("Expected: In"); const e = this.expr(); if (!this.akhir()) this.gagal("Expected: end of statement"); const b = this.blok("for", ["next"]); const ln = this.n.l; this.p++; if (this.n.t === "id") this.p++; return { k: "each", v: v.k, nama: v.v, e, b, l, ln }; }
            const v = this.nama(); if (!this.ambilOp("=")) this.gagal("Expected: ="); const a = this.expr(); if (!this.ambil("to")) this.gagal("Expected: To"); const z = this.expr(); let st = null; if (this.ambil("step")) st = this.expr();
            if (!this.akhir()) this.gagal("Expected: end of statement"); const b = this.blok("for", ["next"]); const nx = this.n; this.p++;
            if (this.n.t === "id") { if (this.n.k !== v.k) throw new CErr("Invalid Next control variable reference", nx.l); this.p++; }
            return { k: "for", v: v.k, nama: v.v, a, z, st, b, l, ln: nx.l };
          }
          case "do": {
            this.p++; let pre = null, c1 = null, post = null, c2 = null; if (this.k("while") || this.k("until")) { pre = this.n.k; this.p++; c1 = this.expr(); }
            if (!this.akhir()) this.gagal("Expected: end of statement"); const b = this.blok("do", ["loop"]); const ln = this.n.l; this.p++; if (this.k("while") || this.k("until")) { post = this.n.k; this.p++; c2 = this.expr(); } return { k: "loop", pre, c1, post, c2, b, l, ln };
          }
          case "while": { this.p++; const c1 = this.expr(); if (!this.akhir()) this.gagal("Expected: end of statement"); const b = this.blok("while", ["wend"]); const ln = this.n.l; this.p++; return { k: "loop", pre: "while", c1, b, l, ln }; }
          case "with": { this.p++; const o = this.expr(); if (!this.akhir()) this.gagal("Expected: end of statement"); const b = this.blok("with", ["end with"]); this.p += 2; return { k: "with", o, b, l }; }
          case "exit": { this.p++; const w = this.n; if (w.t !== "id" || !["sub", "for", "do", "function"].includes(w.k)) this.gagal("Expected: Do or For or Sub or Function or Property"); this.p++; return { k: "exit", w: w.k, l }; }
          case "goto": { this.p++; const n = this.n; this.p++; return { k: "goto", n: String(n.v).toLowerCase(), l }; }
          case "on": { this.p++; if (!(this.n.t === "id" && this.n.k === "error")) this.gagal("Expected: Error"); this.p++; if (this.ambil("resume")) { if (!this.ambil("next")) this.gagal("Expected: Next"); return { k: "onerr", m: "next", l }; } if (!this.ambil("goto")) this.gagal("Expected: GoTo or Resume"); const n = this.n; this.p++; return { k: "onerr", m: "goto", n: String(n.v).toLowerCase(), l }; }
          case "resume": this.p++; if (!this.akhir()) this.p++; return { k: "resume", l };
          case "end": this.p++; return { k: "end", l };
          case "stop": this.p++; return { k: "stop", l };
          case "sub": case "function": this.gagal(BUKA[ctx] || "Expected End Sub");
        }
        if (KATA.has(x.k) && x.k !== "is" && x.k !== "new") this.gagal(x.k === "then" || x.k === "to" || x.k === "step" ? "Syntax error" : "Expected: end of statement");
      }
      const p0 = this.p, a = this.post();
      if (this.ambilOp("=")) { const v = this.expr(); return { k: "let", a, v, l }; }
      if (this.akhir() || this.k("else")) return a.k === "call" ? { k: "do", f: a.f, a: a.a, l } : { k: "do", f: a, a: [], l, polos: true };
      /* argumen tanpa kurung: MsgBox "x", 64  atau  MsgBox ("a") & "b" */
      const x2 = this.n;
      if (x2.t === "op" && a.k === "call" && a.kl && x2.v !== "-") { this.p = p0; const f = this.post(true); return { k: "do", f, a: this.args(false), l }; }
      if (x2.t === "op" && !["-", "(", "."].includes(x2.v)) { if (x2.v === ",") this.gagal("Expected: ="); this.gagal(x2.v === "<" || x2.v === ">" || x2.v === "<>" ? "Expected: =" : "Syntax error"); }
      if (x2.t === "bad") this.gagal("Syntax error");
      if (!x2.sp && x2.t !== "str") this.gagal("Expected: end of statement");
      const f = a.k === "call" ? a : a; return { k: "do", f, a: this.args(false), l };
    }
    jika(l) {
      this.p++; const c = this.expr(); if (!this.ambil("then")) this.gagal("Expected: Then or GoTo");
      if (this.n.t !== "nl" && this.n.t !== "eof") {
        const baris = stop => { const o = []; while (this.n.t !== "nl" && this.n.t !== "eof" && !(stop && this.k("else"))) { if (this.ambilOp(":")) continue; o.push(this.stmt("if")); if (!this.akhir() && !(stop && this.k("else"))) this.gagal(this.n.t === "bad" ? "Syntax error" : "Expected: end of statement"); } return o; };
        const b = baris(true); let e = null; if (this.ambil("else")) e = baris(false); return { k: "if", cs: [{ c, b, l }], e, l, satu: true };
      }
      const cs = [{ c, l, b: this.blok("if", ["elseif", "else", "end if"]) }]; let e = null;
      while (this.k("elseif")) { const el = this.n.l; this.p++; const c2 = this.expr(); if (!this.ambil("then")) this.gagal("Expected: Then or GoTo"); cs.push({ c: c2, l: el, b: this.blok("if", ["elseif", "else", "end if"]) }); }
      if (this.ambil("else")) { if (this.k("if") ) { /* Else If ditulis terpisah: di VBA jadi If baru di dalam Else */ } else if (!this.akhir()) this.gagal("Expected: end of statement"); e = this.blok("if", ["end if", "else", "elseif"]); if (!(this.kunci() === "end if")) this.gagal(PENUTUP.else); }
      this.p += 2; return { k: "if", cs, e, l };
    }
    args(kurung) {
      const a = []; if (kurung && this.op(")")) return a;
      for (;;) {
        if (this.op(",")) { a.push({ v: null }); this.p++; if ((kurung && this.op(")")) || this.akhir()) { a.push({ v: null }); break; } continue; }
        let nm = null; if (this.n.t === "id" && this.at(1).t === "op" && this.at(1).v === ":=") { nm = this.n.k; this.p += 2; }
        a.push({ v: this.expr(), n: nm });
        if (this.ambilOp(",")) { if ((kurung && this.op(")")) || (!kurung && this.akhir())) { if (!kurung) this.gagal("Expected: expression"); break; } continue; }
        break;
      }
      return a;
    }
    expr() { return this.bin(0); }
    bin(t) {
      const T = [["or", "xor"], ["and"], "not", ["=", "<>", "<", ">", "<=", ">=", "is", "like"], ["&"], ["+", "-"], ["mod"], ["\\"], ["*", "/"], "neg", ["^"]];
      if (t >= T.length) return this.post();
      const g = T[t];
      if (g === "not") { if (this.k("not")) { this.p++; return { k: "un", op: "not", a: this.bin(t) }; } return this.bin(t + 1); }
      if (g === "neg") { if (this.op("-") || this.op("+")) { const o = this.n.v; this.p++; const a = this.bin(t); return o === "-" ? { k: "un", op: "-", a } : a; } return this.bin(t + 1); }
      let a = this.bin(t + 1);
      for (;;) { const x = this.n, v = x.t === "op" ? x.v : x.t === "id" ? x.k : null; if (v === null || !g.includes(v)) return a; this.p++; a = { k: "bin", op: v, a, b: this.bin(t + 1), l: x.l }; }
    }
    post(tanpa) {
      const x = this.n; let a;
      if (x.t === "num") { this.p++; return { k: "num", v: x.v }; }
      if (x.t === "str") { this.p++; return { k: "str", v: x.v }; }
      if (x.t === "date") { this.p++; if (x.v === null) this.gagal("Syntax error", x); return { k: "date", v: x.v }; }
      if (x.t === "brk") { this.p++; a = { k: "call", f: { k: "id", n: "range", nama: "Range", l: x.l }, a: [{ v: { k: "str", v: x.v } }] }; }
      else if (x.t === "op" && x.v === "(") { this.p++; const e = this.expr(); if (!this.ambilOp(")")) this.gagal("Expected: )"); a = { k: "kur", a: e }; }
      else if (x.t === "op" && x.v === ".") { this.p++; const m = this.n; if (m.t !== "id") this.gagal("Expected: identifier"); this.p++; a = { k: "mem", o: null, n: m.k, nama: m.v, l: x.l }; }
      else if (x.t === "id" && x.k === "new") { this.p++; return { k: "new", n: this.nama().k }; }
      else if (x.t === "id" && !KATA.has(x.k)) { this.p++; a = { k: "id", n: x.k, nama: x.v, l: x.l }; }
      else { if (x.t === "bad") this.gagal("Syntax error"); this.gagal("Expected: expression"); }
      for (;;) {
        const y = this.n;
        if (y.t === "op" && y.v === "(" && a.k !== "kur" && a.k !== "num") { if (tanpa) return a; const kl = y.sp; this.p++; const g = this.args(true); if (!this.ambilOp(")")) this.gagal("Expected: list separator or )"); a = { k: "call", f: a, a: g, l: y.l, kl }; continue; }
        if (y.t === "op" && y.v === "." && !(y.sp && this.at(1).t === "num")) { this.p++; const m = this.n; if (m.t !== "id") this.gagal(m.t === "nl" || m.t === "eof" ? "Expected: identifier" : "Syntax error"); this.p++; a = { k: "mem", o: a, n: m.k, nama: m.v, l: m.l }; continue; }
        return a;
      }
    }
  }
  const parse = src => new P(lex(src)).modul();

  /* cek satu baris saat kursor pindah (seperti Auto Syntax Check) */
  function cekBaris(s) {
    const t = lex(s); if (t[0].t === "nl") return null;
    const q = new P(t), k = q.kunci();
    const habis = () => { if (!q.akhir()) q.gagal(q.n.t === "bad" ? "Syntax error" : "Expected: end of statement"); };
    try {
      if (["end if", "end sub", "end function", "end select", "end with"].includes(k)) { q.p += 2; habis(); }
      else if (k === "wend") { q.p++; habis(); }
      else if (k === "else") { q.p++; if (!q.akhir()) q.stmt("if"); }
      else if (k === "next") { q.p++; if (q.n.t === "id") q.p++; habis(); }
      else if (k === "loop") { q.p++; if (q.k("while") || q.k("until")) { q.p++; q.expr(); } habis(); }
      else if (k === "elseif") { q.p++; q.expr(); if (!q.ambil("then")) q.gagal("Expected: Then or GoTo"); }
      else if (k === "if") { q.p++; q.expr(); if (!q.ambil("then")) q.gagal("Expected: Then or GoTo"); if (!q.akhir()) { q.p = 0; q.stmt("if"); habis(); } }
      else if (k === "do") { q.p++; if (q.k("while") || q.k("until")) { q.p++; q.expr(); } habis(); }
      else if (k === "while") { q.p++; q.expr(); habis(); }
      else if (k === "with") { q.p++; q.expr(); habis(); }
      else if (k === "select") { q.p++; if (!q.ambil("case")) q.gagal("Expected: Case"); q.expr(); habis(); }
      else if (k === "case") { const u = new P(lex("Select Case 1\n" + s + "\nEnd Select")); u.stmt("sub"); }
      else if (k === "for") { q.p++; if (q.ambil("each")) { q.nama(); if (!q.ambil("in")) q.gagal("Expected: In"); q.expr(); } else { q.nama(); if (!q.ambilOp("=")) q.gagal("Expected: ="); q.expr(); if (!q.ambil("to")) q.gagal("Expected: To"); q.expr(); if (q.ambil("step")) q.expr(); } habis(); }
      else if (["sub", "function", "private", "public", "option", "static", "attribute"].includes(k)) { const w = s.trim(); if (/^(private |public |static )*(sub|function)\b/i.test(w)) { const f = /function/i.test(w.split("(")[0]); new P(lex(w + "\nEnd " + (f ? "Function" : "Sub"))).modul(); } }
      else { q.stmt("sub"); while (q.ambilOp(":")) { if (!q.akhir()) q.stmt("sub"); } habis(); }
      return null;
    } catch (e) { if (e.kind) return e.message; throw e; }
  }

  /* ---------- merapikan ejaan seperti VBE ---------- */
  const NAMA = {};
  ("And As ByRef ByVal Call Case Const Dim Do Each Else ElseIf End Exit For Function GoTo If In Is Let Like Loop Mod New Next Not On Error Option Explicit Optional Or Preserve Private Public ReDim Resume Select Set Static Step Stop Sub Then To Until Wend While With Xor True False Nothing Empty Null Me " +
    "Integer Long Byte Double Single Currency String Boolean Date Variant Object Worksheet Workbook Range Control " +
    "ActiveCell ActiveSheet ActiveWorkbook ThisWorkbook Application Cells Columns Rows Selection Sheets Worksheets WorksheetFunction " +
    "MsgBox InputBox Val Str CStr CInt CLng CDbl CCur CDate CBool Trim LTrim RTrim UCase LCase Len Left Right Mid InStr Replace Format FormatNumber Now Time Day Month Year Hour Minute Second DateValue TimeValue DateSerial TimeSerial IsNumeric IsEmpty IsDate IsNull Abs Int Fix Sqr Round Rnd Chr Asc Space IIf RGB TypeName Array UBound LBound Split Join DateDiff DateAdd Unload Load " +
    "Value Value2 Text Formula FormulaR1C1 Row Column Address Offset Resize Count EntireRow EntireColumn CurrentRegion Interior Color ColorIndex Font Bold Italic Underline Size Name HorizontalAlignment NumberFormat Borders LineStyle Activate Copy Paste PasteSpecial Cut Clear ClearContents Delete Insert AutoFit Find Visible Protect Unprotect Save Parent CutCopyMode ScreenUpdating DisplayAlerts Quit Goto Merge ColumnWidth " +
    "Show Hide Caption AddItem RemoveItem List ListCount ListIndex RowSource SetFocus Enabled Locked PasswordChar BackColor ForeColor Controls Tag Number Description Err " +
    "Sum Max Min CountA CountIf SumIf Average VLookup Match " +
    "vbYes vbNo vbOK vbCancel vbRetry vbAbort vbIgnore vbOKOnly vbOKCancel vbYesNo vbYesNoCancel vbRetryCancel vbCritical vbQuestion vbExclamation vbInformation vbDefaultButton2 vbCrLf vbNewLine vbTab vbLf vbCr vbNullString vbRed vbGreen vbBlue vbYellow vbWhite vbBlack vbCyan vbMagenta " +
    "xlUp xlDown xlToLeft xlToRight xlNone xlPasteValues xlPasteAll xlPasteFormats xlCenter xlLeft xlRight xlContinuous xlValues xlWhole xlPart xlSolid xlAutomatic").split(" ").forEach(w => NAMA[w.toLowerCase()] = w);
  function rapikan(s, tambahan) {
    const t = lex(s).filter(x => x.t !== "nl" && x.t !== "eof"); if (!t.length || t.some(x => x.t === "bad")) return s;
    const indent = s.match(/^\s*/)[0], ujung = t[t.length - 1].e, sisa = s.slice(ujung); let o = indent;
    const teks = x => { if (x.t !== "id") return s.slice(x.c, x.e); const k = x.k, a = s.slice(x.c, x.e); return (tambahan && tambahan[k]) || NAMA[k] || a; };
    t.forEach((x, i) => {
      const y = t[i - 1], z = y && t[i - 2]; let sp = "";
      if (y) {
        const opn = v => v && v.t === "op";
        const unary = opn(y) && y.v === "-" && (!z || (opn(z) && z.v !== ")") || (z.t === "id" && KATA.has(z.k)));
        if (opn(x) && [",", ")"].includes(x.v)) sp = "";
        else if (opn(x) && x.v === ":") sp = "";
        else if (opn(x) && x.v === ".") sp = x.sp && (y.t === "id" && KATA.has(y.k) || opn(y) && !["(", ")"].includes(y.v)) ? " " : "";
        else if (opn(x) && x.v === "(") sp = y.t === "id" ? ((KATA.has(y.k) && !(z && z.v === ".")) || (y.k === "msgbox" && (i === 1 || ["then", "else"].includes(z.k)) && t[t.length - 1].v === ")") || (x.sp && i === 1) ? " " : "") : opn(y) && ["(", "."].includes(y.v) || unary ? "" : " ";
        else if (opn(x) && x.v === ":=" || opn(y) && y.v === ":=") sp = "";
        else if (opn(y) && (y.v === "(" || y.v === "." || y.v === "!")) sp = "";
        else if (unary) sp = "";
        else sp = " ";
      }
      let w = teks(x); if (y && y.t === "op" && y.v === "." && x.t === "id") w = NAMA[x.k] && !["If", "Then"].includes(NAMA[x.k]) ? NAMA[x.k] : (tambahan && tambahan[x.k]) || s.slice(x.c, x.e);
      o += sp + w;
      if (x.t === "str" && s[x.e - 1] !== '"') o += '"'; else if (x.t === "str" && x.e - x.c === 1) o += '"';
    });
    if (/^\s*(private |public )?(sub|function)\s+[a-z]\w*\s*$/i.test(o) && !sisa.includes("(")) o += "()";
    return o + (sisa.trim() ? (/^\s/.test(sisa) ? sisa : " " + sisa) : "");
  }

  /* ---------- konversi nilai ---------- */
  const isStr = v => typeof v === "string", isNum = v => typeof v === "number";
  const polaAngka = /^\s*[-+]?(\d[\d,]*\.?\d*|\.\d+)(e[-+]?\d+)?\s*$/i;
  const angkaTeks = s => polaAngka.test(s) ? parseFloat(s.replace(/,/g, "")) : null;
  function num(v) { if (isNum(v)) return v; if (v === undefined || v === null) return 0; if (v === true) return -1; if (v === false) return 0; if (v instanceof VDate) return v.n; if (isStr(v)) { const a = angkaTeks(v); if (a === null) throw new RErr(13); return a; } if (v && v.galat) throw new RErr(13); throw new RErr(v === Nothing ? 91 : 13); }
  const angkaKeTeks = n => { if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n); let s = String(+n.toPrecision(15)); return s.replace(/e\+?(-?)(\d)$/, "E$10$2").replace("e+", "E+").replace("e-", "E-"); };
  function str(v) { if (isStr(v)) return v; if (v === undefined || v === null) return ""; if (isNum(v)) return angkaKeTeks(v); if (v === true) return "True"; if (v === false) return "False"; if (v instanceof VDate) return teksTanggal(v.n); throw new RErr(v === Nothing ? 91 : 13); }
  function bool(v) { if (v === true || v === false) return v; if (isStr(v)) { if (/^true$/i.test(v)) return true; if (/^false$/i.test(v)) return false; } return num(v) !== 0; }
  const bulat = n => { const f = Math.floor(n), d = n - f; return Math.abs(d - .5) < 1e-9 ? (f % 2 === 0 ? f : f + 1) : Math.round(n); };
  function keTipe(v, ty) {
    switch (ty[0]) {
      case "I": { const n = bulat(num(v)); if (n > 32767 || n < -32768) throw new RErr(6); return n; }
      case "L": { const n = bulat(num(v)); if (n > 2147483647 || n < -2147483648) throw new RErr(6); return n; }
      case "D": return num(v);
      case "S": return str(v);
      case "B": return bool(v);
      case "T": if (v instanceof VDate) return v; if (isStr(v)) { const d = bacaTanggal(v); if (d === null) throw new RErr(13); return new VDate(d); } return new VDate(num(v));
      default: return v;
    }
  }
  const awalTipe = ty => ({ I: 0, L: 0, D: 0, S: "", B: false, O: Nothing }[ty[0]] ?? (ty === "T" ? new VDate(0) : undefined));

  function format(v, f) {
    if (f === undefined || f === "") return str(v);
    const k = f.toLowerCase();
    if (k === "general number") return str(num(v));
    if (k === "currency" || k === "standard" || k === "fixed") f = k === "fixed" ? "0.00" : "#,##0.00";
    if (k === "short date") f = "dd/mm/yyyy"; if (k === "long date") f = "dddd, dd mmmm yyyy"; if (k === "short time") f = "hh:mm"; if (k === "long time") f = "hh:mm:ss";
    if (/[dmyh]/i.test(f.replace(/"[^"]*"/g, "")) && !/[#0]/.test(f)) {
      let n; if (v instanceof VDate) n = v.n; else if (isStr(v)) { n = bacaTanggal(v); if (n === null) return v; } else n = num(v);
      const t = dariSerial(n), HR = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"], BL = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
      let jam = false; const pm = /am\/pm/i.test(f);
      return f.replace(/"([^"]*)"|am\/pm|d{1,4}|m{1,4}|y{2,4}|h{1,2}|n{1,2}|s{1,2}/gi, (w, q) => {
        if (q !== undefined) return q; const c = w[0].toLowerCase(), g = w.length; if (/am\/pm/i.test(w)) return t.h < 12 ? "AM" : "PM";
        if (c === "d") return g === 1 ? t.d : g === 2 ? dua(t.d) : g === 3 ? HR[t.w].slice(0, 3) : HR[t.w];
        if (c === "y") return g <= 2 ? dua(t.y % 100) : t.y; if (c === "h") { jam = true; const h = pm ? (t.h % 12 || 12) : t.h; return g === 2 ? dua(h) : h; }
        if (c === "n") return g === 2 ? dua(t.i) : t.i; if (c === "s") return g === 2 ? dua(t.s) : t.s;
        if (c === "m") { if (jam) { jam = false; return g === 2 ? dua(t.i) : t.i; } return g === 1 ? t.m : g === 2 ? dua(t.m) : g === 3 ? BL[t.m - 1].slice(0, 3) : BL[t.m - 1]; } return w;
      });
    }
    if (/[#0]/.test(f)) {
      if (isStr(v) && angkaTeks(v) === null) return v; let n = num(v); const bg = f.split(";"); let g = bg[0], neg = n < 0; if (neg && bg[1]) { g = bg[1]; n = -n; neg = false; } if (n === 0 && bg[2] !== undefined) g = bg[2];
      if (!/[#0]/.test(g)) return g.replace(/"/g, "");
      const m = g.match(/[#0,.]*[#0][#0,.]*/)[0], [bi, de = ""] = m.split("."), persen = g.includes("%"); if (persen) n *= 100;
      let s = Math.abs(n).toFixed(de.length); let [a, b = ""] = s.split("."); a = a.replace(/^0+(?=\d)/, ""); const min = (bi.match(/0/g) || []).length; if (a === "0" && min === 0) a = ""; a = a.padStart(min, "0"); if (bi.includes(",")) a = a.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
      let mb = (de.match(/0/g) || []).length; while (b.length > mb && b.endsWith("0")) b = b.slice(0, -1);
      return (neg ? "-" : "") + g.replace(m, () => a + (b ? "." + b : "")).replace(/["\\]/g, "").replace(/_./g, "");
    }
    return k === "@" ? str(v) : f;
  }

  return { PESAN, CErr, RErr, Berhenti, VDate, Nothing, keSerial, dariSerial, sekarang, bacaTanggal, teksTanggal, lex, P, parse, cekBaris, rapikan, NAMA, KATA, num, str, bool, bulat, keTipe, awalTipe, angkaTeks, format, dua };
})();
if (typeof module !== "undefined") module.exports = VBA;

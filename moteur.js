/* Petit moteur de formules Excel en français : lit, calcule et explique les erreurs. */
(function (g) {
class Err { constructor(e) { this.e = e; } toString() { return this.e; } }
class Faute extends Error {}
const NA = new Err("#N/A"), VAL = new Err("#VALEUR!"), DIV = new Err("#DIV/0!"), REF = new Err("#REF!"), NUM = new Err("#NOMBRE!"), CALC = new Err("#CALC!");
const isE = v => v instanceof Err, isA = v => Array.isArray(v);
const colN = s => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0), colL = n => { let s = ""; while (n) { s = String.fromCharCode(65 + (n - 1) % 26) + s; n = Math.floor((n - 1) / 26); } return s; };
const sansAcc = s => String(s).normalize("NFD").replace(/[\u0300-\u036f]/g, "");
/* dates : numéro de série Excel */
const J0 = Date.UTC(1899, 11, 30), jour = 864e5;
const serie = (a, m, j) => Math.round((Date.UTC(a, m - 1, j) - J0) / jour), dt = n => new Date(J0 + Math.floor(n) * jour);
const auj = () => { const d = new Date(); return serie(d.getFullYear(), d.getMonth() + 1, d.getDate()); };
/* ce qu'on tape dans une cellule */
function lire(t) {
  if (t === null || t === undefined) return null;
  t = String(t).trim(); let m;
  if (t === "") return null;
  if (t[0] === "'") return t.slice(1).replace(/·/g, " ");
  if (/^-?\d+(,\d+)?$/.test(t)) return parseFloat(t.replace(",", "."));
  if ((m = t.match(/^(-?\d+(?:,\d+)?) ?%$/))) return parseFloat(m[1].replace(",", ".")) / 100;
  if ((m = t.match(/^(\d\d?)\/(\d\d?)\/(\d{4})$/))) return serie(+m[3], +m[2], +m[1]);
  if (/^vrai$/i.test(t)) return true; if (/^faux$/i.test(t)) return false;
  return t;
}
const fmtDe = t => /^\d\d?\/\d\d?\/\d{4}$/.test(String(t).trim()) ? "d" : /^-?\d+(,\d+)? ?%$/.test(String(t).trim()) ? "%" : "";
const p2 = n => String(n).padStart(2, "0");
function montre(v, f) {
  if (v === null || v === undefined) return "";
  if (isE(v)) return v.e;
  if (v === true) return "VRAI"; if (v === false) return "FAUX";
  if (typeof v === "number") {
    if (f === "d") { const d = dt(v); return p2(d.getUTCDate()) + "/" + p2(d.getUTCMonth() + 1) + "/" + d.getUTCFullYear(); }
    if (f === "%") return String(+(v * 100).toFixed(2)).replace(".", ",") + " %";
    return String(+v.toPrecision(11)).replace(".", ",");
  }
  return String(v);
}
/* ---------- lecture de la formule ---------- */
const EN = { SUM: "SOMME", IF: "SI", AVERAGE: "MOYENNE", VLOOKUP: "RECHERCHEV", XLOOKUP: "RECHERCHEX", COUNTIF: "NB.SI", COUNTIFS: "NB.SI.ENS", SUMIF: "SOMME.SI", SUMIFS: "SOMME.SI.ENS", MATCH: "EQUIV", IFERROR: "SIERREUR", FILTER: "FILTRE", SORT: "TRIER", AND: "ET", OR: "OU", NOT: "NON", COUNT: "NB", COUNTA: "NBVAL", ROUND: "ARRONDI", LEFT: "GAUCHE", RIGHT: "DROITE", MID: "STXT", LEN: "NBCAR", TODAY: "AUJOURDHUI", TEXT: "TEXTE", IFS: "SI.CONDITIONS", TRIM: "SUPPRESPACE" };
function jetons(s) {
  const o = []; let i = 0, m;
  const re = r => { r.lastIndex = i; const x = r.exec(s); if (x) i = r.lastIndex; return x; };
  while (i < s.length) {
    const p = i;
    if (re(/\s+/y)) continue;
    if (s[i] === '"') {
      if (!(m = re(/"((?:[^"]|"")*)"/y))) throw new Faute("Il manque un guillemet \" pour fermer un texte.");
      o.push({ t: "txt", v: m[1].replace(/""/g, '"'), p }); continue;
    }
    if (/[“”«»]/.test(s[i])) throw new Faute("Utilise les guillemets droits \" (et pas “ ” ou « »).");
    if ((m = re(/\$?([A-Za-z]{1,2}):\$?([A-Za-z]{1,2})(?![\w.(])/y))) { o.push({ t: "cols", a: colN(m[1].toUpperCase()), b: colN(m[2].toUpperCase()), p }); continue; }
    if ((m = re(/\$?([A-Za-z]{1,2})\$?([1-9]\d{0,4})(?![\w.(])/y))) { o.push({ t: "ref", c: colN(m[1].toUpperCase()), l: +m[2], p }); continue; }
    if ((m = re(/\d+(?:,\d+)?/y))) { if (s[i] === "." && /\d/.test(s[i + 1] || "")) throw new Faute("En français, les décimales s'écrivent avec une virgule : 0,5 et pas 0.5."); o.push({ t: "num", v: parseFloat(m[0].replace(",", ".")), p }); continue; }
    if ((m = re(/[A-Za-zÀ-ÿ_][\wÀ-ÿ.]*/y))) { o.push({ t: "nom", v: m[0], p }); continue; }
    if (/^(=<|=>)/.test(s.slice(i))) throw new Faute("Le signe = se met en dernier : écris <= ou >=.");
    if ((m = re(/<=|>=|<>|[-+*\/^&=<>();:%]/y))) { o.push({ t: "op", v: m[0], p }); continue; }
    if (s[i] === ",") throw new Faute("Dans l'Excel français, on sépare avec un point-virgule ; et pas une virgule.");
    if (s[i] === "'") throw new Faute("Un texte se met entre guillemets \" et pas entre apostrophes.");
    throw new Faute("Je ne comprends pas ce signe : " + s[i]);
  }
  return o;
}
function lireFormule(src) {
  const s = String(src).trim();
  if (s[0] !== "=") throw new Faute("Une formule commence toujours par le signe =.");
  const T = jetons(s.slice(1)); let k = 0;
  if (!T.length) throw new Faute("Écris ta formule après le signe =.");
  const est = v => T[k] && T[k].t === "op" && T[k].v === v, prend = v => est(v) && ++k;
  const bin = (ops, sous) => () => { let a = sous(); while (T[k] && T[k].t === "op" && ops.includes(T[k].v)) { const o = T[k++].v; a = { t: "bin", o, a, b: sous() }; } return a; };
  const comp = bin(["=", "<", ">", "<=", ">=", "<>"], bin(["&"], bin(["+", "-"], bin(["*", "/"], bin(["^"], signe)))));
  function signe() { if (prend("-")) return { t: "neg", a: signe() }; if (prend("+")) return signe(); let a = atome(); while (prend("%")) a = { t: "bin", o: "/", a, b: { t: "val", v: 100 } }; return a; }
  function atome() {
    const j = T[k++];
    if (!j) throw new Faute("La formule s'arrête trop tôt : il manque quelque chose à la fin.");
    if (j.t === "num" || j.t === "txt") return { t: "val", v: j.v };
    if (j.t === "cols") return { t: "cols", a: Math.min(j.a, j.b), b: Math.max(j.a, j.b) };
    if (j.t === "ref") {
      if (prend(":")) { const b = T[k++]; if (!b || b.t !== "ref") throw new Faute("Après les deux-points : il faut une cellule, par exemple A2:A9."); return { t: "plage", c1: Math.min(j.c, b.c), l1: Math.min(j.l, b.l), c2: Math.max(j.c, b.c), l2: Math.max(j.l, b.l) }; }
      return { t: "ref", c: j.c, l: j.l };
    }
    if (j.t === "nom") {
      if (prend("(")) {
        const n = j.v.toUpperCase(), args = [];
        if (!prend(")")) for (;;) {
          if (est(";") || est(")")) args.push({ t: "vide" }); else args.push(comp());
          if (prend(";")) continue;
          if (prend(")")) break;
          throw new Faute(T[k] ? "Dans " + n + "(…), il manque un point-virgule ; ou un signe entre deux éléments." : "Il manque une parenthèse ) à la fin.");
        }
        return { t: "fn", n, args };
      }
      if (/^vrai$/i.test(j.v)) return { t: "val", v: true }; if (/^faux$/i.test(j.v)) return { t: "val", v: false };
      return { t: "nom", n: j.v.toUpperCase(), brut: j.v };
    }
    if (j.v === "(") { const a = comp(); if (!prend(")")) throw new Faute("Il manque une parenthèse )."); return a; }
    throw new Faute(j.v === ")" ? "Il y a une parenthèse ) en trop, ou rien avant elle." : "Le signe " + j.v + " est mal placé.");
  }
  const a = comp();
  if (k < T.length) throw new Faute(est(")") ? "Il y a une parenthèse ) en trop." : est(";") ? "Il y a un point-virgule ; en dehors des parenthèses." : "Il manque un signe entre deux éléments de ta formule. Un texte doit être entre guillemets.");
  return a;
}
/* ---------- calcul ---------- */
const un = v => isA(v) ? v[0][0] : v;
const nb = v => { if (isE(v)) throw v; if (v === null || v === undefined || v === "" && false) return 0; if (typeof v === "number") return v; if (v === true) return 1; if (v === false) return 0; const x = lire(v); if (typeof x === "number") return x; throw VAL; };
const tx = v => { if (isE(v)) throw v; return montre(v); };
const bo = v => { if (isE(v)) throw v; if (typeof v === "string") { if (/^vrai$/i.test(v)) return true; if (/^faux$/i.test(v)) return false; throw VAL; } return !!v; };
const rang = v => typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2;
function cmp(a, b) {
  if (a === null || a === undefined) a = typeof b === "string" ? "" : typeof b === "boolean" ? false : 0;
  if (b === null || b === undefined) b = typeof a === "string" ? "" : typeof a === "boolean" ? false : 0;
  if (rang(a) !== rang(b)) return rang(a) - rang(b);
  if (typeof a === "string") { a = a.toLowerCase(); b = b.toLowerCase(); return a === b ? 0 : a.localeCompare(b, "fr") || (a < b ? -1 : 1); }
  return a < b ? -1 : a > b ? 1 : 0;
}
const tab = v => isA(v) ? v : [[v === undefined ? null : v]];
function lift(f, args) {
  const g = (...x) => { for (const v of x) if (isE(v)) return v; try { return f(...x); } catch (e) { if (isE(e)) return e; throw e; } };
  if (!args.some(isA)) return g(...args);
  const A = args.map(tab), L = Math.max(...A.map(a => a.length)), C = Math.max(...A.map(a => a[0].length));
  return Array.from({ length: L }, (_, i) => Array.from({ length: C }, (_, j) => { const x = A.map(a => { const r = a.length === 1 ? a[0] : a[i]; if (!r) return NA; const v = r.length === 1 ? r[0] : r[j]; return v === undefined && r.length !== 1 ? NA : v; }); return g(...x); }));
}
const OPS = { "+": (a, b) => nb(a) + nb(b), "-": (a, b) => nb(a) - nb(b), "*": (a, b) => nb(a) * nb(b), "/": (a, b) => { const d = nb(b), n = nb(a); if (!d) throw DIV; return n / d; }, "^": (a, b) => Math.pow(nb(a), nb(b)), "&": (a, b) => tx(a) + tx(b),
  "=": (a, b) => cmp(a, b) === 0, "<": (a, b) => cmp(a, b) < 0, ">": (a, b) => cmp(a, b) > 0, "<=": (a, b) => cmp(a, b) <= 0, ">=": (a, b) => cmp(a, b) >= 0, "<>": (a, b) => cmp(a, b) !== 0 };
const nums = (args, dur) => { const o = []; for (const a of args) if (isA(a)) for (const r of a) for (const v of r) { if (isE(v)) throw v; if (typeof v === "number") o.push(v); } else if (a !== undefined) o.push(nb(a)); return o; };
const plat = a => tab(a).flat();
function critere(c) {
  if (isE(c)) return v => isE(v) && v.e === c.e;
  let o = "=", x = c === null || c === undefined ? 0 : c;
  if (typeof x === "string") { const m = x.match(/^(<=|>=|<>|=|<|>)([\s\S]*)$/); if (m) { o = m[1]; x = m[2]; } const y = lire(x); if (typeof y === "number" || typeof y === "boolean") x = y; }
  if (typeof x === "string") {
    if (o === "=" || o === "<>") {
      if (x === "") return v => (v === null || v === "") === (o === "=");
      const r = new RegExp("^" + x.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, "[\\s\\S]*").replace(/\?/g, "[\\s\\S]") + "$", "i");
      return v => (typeof v === "string" && r.test(v)) === (o === "=");
    }
    return v => typeof v === "string" && OPS[o](v, x);
  }
  return v => { if (o === "<>") return v !== x; return typeof v === typeof x && OPS[o](v, x); };
}
function ens(paires) {
  if (paires.length % 2) throw new Faute("Les critères vont par deux : une plage, puis ce qu'on y cherche.");
  const P = []; for (let i = 0; i < paires.length; i += 2) P.push([plat(paires[i]), critere(un(paires[i + 1]))]);
  if (P.some(p => p[0].length !== P[0][0].length)) throw VAL;
  return P[0][0].map((_, i) => P.every(([a, f]) => f(a[i])));
}
const choisir = (plage, ok) => { const a = plat(plage); if (a.length !== ok.length) throw VAL; return a.filter((v, i) => ok[i] && typeof v === "number"); };
const arr = (x, n, f) => { const p = Math.pow(10, n), y = +(Math.abs(x) * p).toPrecision(14); return Math.sign(x) * f(y) / p; };
const joker = v => typeof v === "string" && /[*?]/.test(v);
function trouve(v, a, mode) {
  let i;
  if (mode === 0 || mode === 2) { const f = mode === 2 && joker(v) ? critere(v) : x => !isE(x) && x !== null && cmp(x, v) === 0; i = a.findIndex(f); return i; }
  if (mode === -2) { let g = 0, d = a.length - 1, r = -1; while (g <= d) { const m = (g + d) >> 1; if (a[m] !== null && !isE(a[m]) && cmp(a[m], v) <= 0) { r = m; g = m + 1; } else d = m - 1; } return r >= 0 && rang(a[r]) === rang(v) ? r : -1; } /* recherche « proche » : liste triée, comme Excel */
  let b = -1; a.forEach((x, k) => { if (x === null || isE(x) || rang(x) !== rang(v)) return; const c = cmp(x, v); if (mode > 0 ? c >= 0 && (b < 0 || cmp(x, a[b]) < 0) : c <= 0 && (b < 0 || cmp(x, a[b]) >= 0 && !(cmp(x, a[b]) === 0 && mode === -1))) b = k; }); return b;
}
const MOIS = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août", "septembre", "octobre", "novembre", "décembre"], JOURS = ["dimanche", "lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi"];
const MC = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."];
function texte(v, f) {
  if (typeof v === "string") { const x = lire(v); if (typeof x !== "number") return v; v = x; }
  v = nb(v);
  if (/[jma]/i.test(f)) { const d = dt(v), J = d.getUTCDate(), M = d.getUTCMonth(), A = d.getUTCFullYear(), S = d.getUTCDay(); return f.replace(/j+|m+|a+/gi, k => { const n = k.length, c = k[0].toLowerCase(); return c === "j" ? n > 3 ? JOURS[S] : n === 3 ? JOURS[S].slice(0, 3) + "." : n === 2 ? p2(J) : String(J) : c === "m" ? n > 3 ? MOIS[M] : n === 3 ? MC[M] : n === 2 ? p2(M + 1) : String(M + 1) : n > 2 ? String(A) : p2(A % 100); }); }
  const m = f.match(/[#0][#0 ]*(,0+)?/); if (!m) return f;
  const pc = f.includes("%"), dec = m[1] ? m[1].length - 1 : 0, ent = m[0].split(",")[0]; let [e, d] = arr(Math.abs(pc ? v * 100 : v), dec, Math.round).toFixed(dec).split(".");
  e = e.padStart((ent.match(/0/g) || []).length, "0"); if (/[#0] [#0]/.test(ent)) e = e.replace(/\B(?=(\d{3})+$)/g, " ");
  return (v < 0 ? "-" : "") + f.replace(m[0], e + (d ? "," + d : ""));
}
const feries = a => new Set(a === undefined ? [] : plat(a).filter(x => typeof x === "number"));
const we = n => { const s = dt(n).getUTCDay(); return s === 0 || s === 6; };
function ajMois(n, k) { const d = dt(n), a = d.getUTCFullYear(), m = d.getUTCMonth() + 1 + k, der = dt(serie(a, m + 1, 0)).getUTCDate(); return serie(a, m, Math.min(d.getUTCDate(), der)); }
/* fonctions qui prennent une valeur à la fois */
const S = {
  ABS: [1, 1, x => Math.abs(nb(x))], ENT: [1, 1, x => Math.floor(nb(x))], MOD: [2, 2, (a, b) => { a = nb(a); b = nb(b); if (!b) throw DIV; return a - b * Math.floor(a / b); }],
  RACINE: [1, 1, x => { x = nb(x); if (x < 0) throw NUM; return Math.sqrt(x); }],
  ARRONDI: [2, 2, (x, n) => arr(nb(x), nb(n), Math.round)], "ARRONDI.SUP": [2, 2, (x, n) => arr(nb(x), nb(n), Math.ceil)], "ARRONDI.INF": [2, 2, (x, n) => arr(nb(x), nb(n), Math.floor)],
  NON: [1, 1, x => !bo(x)],
  GAUCHE: [1, 2, (t, n) => tx(t).slice(0, n === undefined ? 1 : nb(n))], DROITE: [1, 2, (t, n) => { t = tx(t); n = n === undefined ? 1 : nb(n); return n ? t.slice(-n) : ""; }], STXT: [3, 3, (t, d, n) => { if (nb(d) < 1) throw VAL; return tx(t).substr(nb(d) - 1, nb(n)); }],
  NBCAR: [1, 1, t => tx(t).length], SUPPRESPACE: [1, 1, t => tx(t).trim().replace(/ +/g, " ")], MAJUSCULE: [1, 1, t => tx(t).toUpperCase()], MINUSCULE: [1, 1, t => tx(t).toLowerCase()],
  NOMPROPRE: [1, 1, t => tx(t).toLowerCase().replace(/(^|[^a-zà-ÿ])([a-zà-ÿ])/g, (m, a, b) => a + b.toUpperCase())],
  SUBSTITUE: [3, 4, (t, a, b, n) => { t = tx(t); a = tx(a); b = tx(b); if (!a) return t; if (n === undefined) return t.split(a).join(b); let k = 0; return t.split(a).reduce((x, y) => x + (++k === nb(n) ? b : a) + y); }],
  CHERCHE: [2, 3, (a, t, d) => { const i = tx(t).toLowerCase().indexOf(tx(a).toLowerCase(), (d ? nb(d) : 1) - 1); if (i < 0) throw VAL; return i + 1; }], TROUVE: [2, 3, (a, t, d) => { const i = tx(t).indexOf(tx(a), (d ? nb(d) : 1) - 1); if (i < 0) throw VAL; return i + 1; }],
  CNUM: [1, 1, t => { if (typeof t === "number") return t; const x = lire(tx(t).replace(/[\s\u00a0]/g, "")); if (typeof x !== "number") throw VAL; return x; }],
  TEXTE: [2, 2, (v, f) => texte(v, tx(f))], "TEXTE.AVANT": [2, 2, (t, s) => { const i = tx(t).indexOf(tx(s)); if (i < 0) throw NA; return tx(t).slice(0, i); }], "TEXTE.APRES": [2, 2, (t, s) => { const i = tx(t).indexOf(tx(s)); if (i < 0) throw NA; return tx(t).slice(i + tx(s).length); }],
  DATE: [3, 3, (a, m, j) => serie(nb(a), nb(m), nb(j))], ANNEE: [1, 1, n => dt(nb(n)).getUTCFullYear()], MOIS: [1, 1, n => dt(nb(n)).getUTCMonth() + 1], JOUR: [1, 1, n => dt(nb(n)).getUTCDate()],
  JOURSEM: [1, 2, (n, t) => { const d = dt(nb(n)).getUTCDay(); t = t === undefined ? 1 : nb(t); if (t === 1) return d + 1; if (t === 2) return d || 7; if (t === 3) return (d || 7) - 1; throw NUM; }],
  "NO.SEMAINE.ISO": [1, 1, n => { n = Math.floor(nb(n)); const j = n - ((dt(n).getUTCDay() || 7) - 4), a = dt(j).getUTCFullYear(); return Math.floor((j - serie(a, 1, 1)) / 7) + 1; }],
  "FIN.MOIS": [2, 2, (n, k) => { const d = dt(nb(n)); return serie(d.getUTCFullYear(), d.getUTCMonth() + 2 + nb(k), 0); }], "MOIS.DECALER": [2, 2, (n, k) => ajMois(nb(n), nb(k))],
  DATEDIF: [3, 3, (a, b, u) => { a = nb(a); b = nb(b); if (a > b) throw NUM; const x = dt(a), y = dt(b); let m = (y.getUTCFullYear() - x.getUTCFullYear()) * 12 + y.getUTCMonth() - x.getUTCMonth(); if (y.getUTCDate() < x.getUTCDate()) m--; u = tx(u).toLowerCase(); if (u === "d") return b - a; if (u === "m") return m; if (u === "y") return Math.floor(m / 12); if (u === "ym") return m % 12; throw NUM; }]
};
const cond = (f, neutre) => (...a) => { let vu = 0, r = neutre; for (const x of a) for (const v of plat(x)) { if (isE(v)) throw v; if (isA(x) && (typeof v === "string" || v === null)) continue; vu = 1; r = f(r, bo(v)); } if (!vu) throw VAL; return r; };
const moy = a => { if (!a.length) throw DIV; return a.reduce((x, y) => x + y, 0) / a.length; };
const cle = r => JSON.stringify(r.map(v => typeof v === "string" ? v.toLowerCase() : isE(v) ? v.e : v));
const F = {
  SOMME: [1, 99, (...a) => nums(a).reduce((x, y) => x + y, 0)], MOYENNE: [1, 99, (...a) => moy(nums(a))], MIN: [1, 99, (...a) => { const n = nums(a); return n.length ? Math.min(...n) : 0; }], MAX: [1, 99, (...a) => { const n = nums(a); return n.length ? Math.max(...n) : 0; }],
  NB: [1, 99, (...a) => a.flatMap(plat).filter(v => typeof v === "number").length], NBVAL: [1, 99, (...a) => a.flatMap(plat).filter(v => v !== null).length], "NB.VIDE": [1, 1, a => plat(a).filter(v => v === null || v === "").length],
  "GRANDE.VALEUR": [2, 2, (a, k) => { const n = nums([a]).sort((x, y) => y - x)[nb(un(k)) - 1]; if (n === undefined) throw NUM; return n; }], "PETITE.VALEUR": [2, 2, (a, k) => { const n = nums([a]).sort((x, y) => x - y)[nb(un(k)) - 1]; if (n === undefined) throw NUM; return n; }],
  RANG: [2, 3, (v, a, o) => { const n = nums([a]), x = nb(un(v)); if (!n.includes(x)) throw NA; return 1 + n.filter(y => o && nb(un(o)) ? y < x : y > x).length; }],
  ET: [1, 99, cond((r, v) => r && v, true)], OU: [1, 99, cond((r, v) => r || v, false)],
  AUJOURDHUI: [0, 0, auj],
  "NB.SI": [2, 2, (p, c) => lift(x => plat(p).filter(critere(x)).length, [c])], "NB.SI.ENS": [2, 99, (...a) => ens(a).filter(Boolean).length],
  "SOMME.SI": [2, 3, (p, c, s) => choisir(s === undefined ? p : s, ens([p, c])).reduce((x, y) => x + y, 0)], "SOMME.SI.ENS": [3, 99, (s, ...a) => choisir(s, ens(a)).reduce((x, y) => x + y, 0)],
  "MOYENNE.SI": [2, 3, (p, c, s) => moy(choisir(s === undefined ? p : s, ens([p, c])))], "MOYENNE.SI.ENS": [3, 99, (s, ...a) => moy(choisir(s, ens(a)))],
  "MAX.SI.ENS": [3, 99, (s, ...a) => Math.max(0, ...choisir(s, ens(a)))], "MIN.SI.ENS": [3, 99, (s, ...a) => { const n = choisir(s, ens(a)); return n.length ? Math.min(...n) : 0; }],
  SOMMEPROD: [1, 9, (...a) => { const A = a.map(plat); if (A.some(x => x.length !== A[0].length)) throw VAL; return A[0].reduce((s, _, i) => s + A.reduce((p, x) => { if (isE(x[i])) throw x[i]; return p * (typeof x[i] === "number" ? x[i] : 0); }, 1), 0); }],
  RECHERCHEV: [3, 4, (v, t, c, ap) => lift(v => { const T = tab(t), n = nb(un(c)); if (n < 1) throw VAL; if (n > T[0].length) throw REF; const proche = ap === undefined ? true : bo(un(ap)); const i = trouve(v, T.map(r => r[0]), proche ? -2 : 2); if (i < 0) throw NA; return T[i][n - 1]; }, [v])],
  EQUIV: [2, 3, (v, a, m) => lift(v => { const t = m === undefined ? 1 : nb(un(m)), i = trouve(v, plat(a), t === 0 ? 2 : t > 0 ? -2 : 1); if (i < 0) throw NA; return i + 1; }, [v])],
  EQUIVX: [2, 4, (v, a, m) => lift(v => { const i = trouve(v, plat(a), m === undefined ? 0 : nb(un(m))); if (i < 0) throw NA; return i + 1; }, [v])],
  INDEX: [2, 3, (t, l, c) => { const T = tab(t); l = nb(un(l)); if (c === undefined) { if (T.length === 1) { c = l; l = 1; } else c = T[0].length === 1 ? 1 : 0; } else c = nb(un(c)); if (l > T.length || c > T[0].length) throw REF; const R = l ? [T[l - 1]] : T, X = c ? R.map(r => [r[c - 1]]) : R; return X.length === 1 && X[0].length === 1 ? X[0][0] : X; }],
  RECHERCHEX: [3, 6, (v, a, r, sinon, m, sens) => { const A = tab(a), hor = A.length === 1 && A[0].length > 1, L = plat(a), R = tab(r); if ((hor ? R[0].length : R.length) !== L.length) throw VAL; const mode = m === undefined ? 0 : nb(un(m)), inv = sens !== undefined && nb(un(sens)) === -1;
    const une = v => { let i = trouve(v, inv ? [...L].reverse() : L, mode); if (i >= 0 && inv) i = L.length - 1 - i; return i; };
    if (isA(v)) return lift(x => { const i = une(x); return i < 0 ? (sinon === undefined ? NA : un(sinon)) : hor ? R[0][i] : R[i][0]; }, [v]);
    if (isE(v)) throw v; const i = une(v); if (i < 0) { if (sinon === undefined) throw NA; return sinon; } const x = hor ? R.map(q => [q[i]]) : [R[i]]; return x.length === 1 && x[0].length === 1 ? x[0][0] : x; }],
  FILTRE: [2, 3, (t, c, sinon) => { const T = tab(t), C = tab(c), e = C.flat().find(isE); if (e) throw e; if (C.length === T.length && C[0].length === 1) { const r = T.filter((_, i) => bo(C[i][0])); if (r.length) return r; if (sinon !== undefined) return sinon; throw CALC; } throw VAL; }],
  TRIER: [1, 3, (t, k, o) => { const c = k === undefined ? 0 : nb(un(k)) - 1, s = o === undefined ? 1 : nb(un(o)); if (c < 0 || c >= tab(t)[0].length) throw VAL; return [...tab(t)].sort((a, b) => a[c] === null ? 1 : b[c] === null ? -1 : s * cmp(a[c], b[c])); }],
  TRIERPAR: [2, 9, (t, ...k) => { const T = tab(t), K = []; for (let i = 0; i < k.length; i += 2) K.push([plat(k[i]), k[i + 1] === undefined ? 1 : nb(un(k[i + 1]))]); if (K.some(x => x[0].length !== T.length)) throw VAL; return T.map((_, i) => i).sort((a, b) => { for (const [x, s] of K) { const c = cmp(x[a], x[b]); if (c) return s * c; } return a - b; }).map(i => T[i]); }],
  UNIQUE: [1, 1, t => { const v = new Set(); return tab(t).filter(r => { const k = cle(r); return !v.has(k) && v.add(k); }); }],
  PRENDRE: [2, 2, (t, n) => { n = nb(un(n)); return n < 0 ? tab(t).slice(n) : tab(t).slice(0, n); }], CHOISIRCOLS: [2, 9, (t, ...c) => tab(t).map(r => c.map(k => { const x = r[nb(un(k)) - 1]; if (x === undefined) throw VAL; return x; }))],
  SEQUENCE: [1, 4, (l, c, d, p) => { const n = c === undefined ? 1 : nb(un(c)), a = d === undefined ? 1 : nb(un(d)), q = p === undefined ? 1 : nb(un(p)); return Array.from({ length: nb(un(l)) }, (_, i) => Array.from({ length: n }, (_, j) => a + q * (i * n + j))); }],
  CONCAT: [1, 99, (...a) => a.flatMap(plat).map(tx).join("")], "JOINDRE.TEXTE": [3, 99, (s, v, ...a) => a.flatMap(plat).map(tx).filter(x => !bo(un(v)) || x !== "").join(tx(un(s)))],
  "NB.JOURS.OUVRES": [2, 3, (a, b, f) => { a = nb(un(a)); b = nb(un(b)); const h = feries(f), s = a <= b ? 1 : -1; let n = 0; for (let i = Math.min(a, b); i <= Math.max(a, b); i++) if (!we(i) && !h.has(i)) n++; return s * n; }],
  "SERIE.JOUR.OUVRE": [2, 3, (d, n, f) => { d = nb(un(d)); n = nb(un(n)); const h = feries(f), s = Math.sign(n); while (n) { d += s; if (!we(d) && !h.has(d)) n -= s; } return d; }],
  ESTVIDE: [1, 1, v => tab(v).length > 1 ? tab(v).map(r => r.map(x => x === null)) : un(v) === null], ESTNUM: [1, 1, v => isA(v) ? v.map(r => r.map(x => typeof x === "number")) : typeof v === "number"], ESTERREUR: [1, 1, v => isA(v) ? v.map(r => r.map(isE)) : isE(v)], ESTTEXTE: [1, 1, v => isA(v) ? v.map(r => r.map(x => typeof x === "string")) : typeof v === "string"]
};
const ALIAS = { "MAX.SI": "MAX.SI.ENS", "MIN.SI": "MIN.SI.ENS", CONCATENER: "CONCAT", "JOURS.OUVRES": "NB.JOURS.OUVRES", "RANG.EGAL": "RANG" };
const LAZY = {
  SI: [2, 3], "SI.CONDITIONS": [2, 99], SIERREUR: [2, 2], "SI.NON.DISP": [2, 2], LET: [3, 99]
};
/* repère les mots inconnus partout, même dans une partie du SI qui n'est pas utilisée */
function controle(n, noms) {
  if (!n) return;
  if (n.t === "nom" && !noms.has(n.n)) throw new Faute("Excel ne connaît pas « " + n.brut + " ». Si c'est un texte, mets-le entre guillemets : \"" + n.brut + "\".");
  if (n.t === "fn") {
    const f = ALIAS[n.n] || n.n;
    if (!(LAZY[f] || S[f] || F[f])) throw new Faute(EN[f] ? "C'est le nom anglais. En français, " + f + " s'écrit " + EN[f] + "." : "La fonction " + f + " n'existe pas (ou n'est pas dans ce site). Vérifie l'orthographe.");
    if (f === "LET") { noms = new Set(noms); n.args.forEach((a, i) => { if (i % 2 === 0 && i < n.args.length - 1 && a.t === "nom") noms.add(a.n); }); }
    n.args.forEach(a => controle(a, noms));
  }
  controle(n.a && n.a.t ? n.a : null, noms); controle(n.b && n.b.t ? n.b : null, noms);
}
class Feuille {
  constructor(brut) { this.b = brut; this.L = brut.length; this.C = Math.max(1, ...brut.map(r => r.length)); this.m = new Map(); this.multi = new Map(); }
  cell(c, l) {
    const k = c + "," + l; if (this.m.has(k)) { const v = this.m.get(k); if (v === "…") throw new Faute("Ta formule se sert de sa propre cellule : ça tourne en rond (référence circulaire)."); return v; }
    const b = (this.b[l - 1] || [])[c - 1]; let v;
    if (typeof b === "string" && b[0] === "=") { this.m.set(k, "…"); try { v = this.calc(b); } catch (e) { this.m.delete(k); if (e instanceof Faute) { if (/circulaire/.test(e.message)) throw e; v = new Err("#NOM?"); } else throw e; } if (isA(v)) { this.multi.set(k, v); v = un(v); } if (v === null) v = 0; }
    else v = lire(b);
    this.m.set(k, v); return v;
  }
  calc(src) { const a = lireFormule(src); controle(a, new Set()); return this.ev(a, {}); }
  ev(n, env) {
    try { return this.ev0(n, env); } catch (e) { if (isE(e)) return e; throw e; }
  }
  ev0(n, env) {
    switch (n.t) {
      case "val": return n.v;
      case "vide": return undefined;
      case "ref": return this.cell(n.c, n.l);
      case "cols": n = { c1: n.a, c2: n.b, l1: 1, l2: this.L };
      case "plage": { const o = []; for (let l = n.l1; l <= n.l2; l++) { const r = []; for (let c = n.c1; c <= n.c2; c++) r.push(this.cell(c, l)); o.push(r); } return o; }
      case "neg": return lift(a => -nb(a), [this.ev(n.a, env)]);
      case "bin": return lift(OPS[n.o], [this.ev(n.a, env), this.ev(n.b, env)]);
      case "nom": if (n.n in env) return env[n.n]; throw new Faute("Excel ne connaît pas « " + n.brut + " ». Si c'est un texte, mets-le entre guillemets : \"" + n.brut + "\".");
    }
    let f = ALIAS[n.n] || n.n; const A = n.args, D = LAZY[f] || S[f] || F[f];
    if (!D) throw new Faute(EN[f] ? "C'est le nom anglais. En français, " + f + " s'écrit " + EN[f] + "." : "La fonction " + f + " n'existe pas (ou n'est pas dans ce site). Vérifie l'orthographe.");
    if (A.length < D[0]) throw new Faute(f + " a besoin d'au moins " + D[0] + " élément" + (D[0] > 1 ? "s" : "") + " séparés par des ; (tu en as mis " + A.length + ").");
    if (A.length > D[1]) throw new Faute("Il y a trop d'éléments dans " + f + "( ) : " + A.length + " au lieu de " + D[1] + " maximum.");
    if (f === "SI") {
      const c = this.ev(A[0], env), v = x => x ? (r => r === undefined || r === null ? 0 : r)(this.ev(x, env)) : false;
      if (isA(c)) return lift((c, a, b) => c, [c]) && (() => { const a = v(A[1]), b = v(A[2]); const T = c, L = T.length, C = Math.max(T[0].length, isA(a) ? a[0].length : 1, isA(b) ? b[0].length : 1); const at = (x, i, j) => isA(x) ? (x.length === 1 ? x[0] : x[i] || [NA])[(x[0].length === 1 ? 0 : j)] : x; return Array.from({ length: L }, (_, i) => Array.from({ length: C }, (_, j) => { const z = at(T, i, j); return isE(z) ? z : bo(z) ? at(a, i, j) : at(b, i, j); })); })();
      return bo(c) ? v(A[1]) : v(A[2]);
    }
    if (f === "SI.CONDITIONS") { if (A.length % 2) throw new Faute("SI.CONDITIONS va par deux : une condition ; un résultat ; une condition ; un résultat…"); for (let i = 0; i < A.length; i += 2) if (bo(un(this.ev(A[i], env)))) return this.ev(A[i + 1], env); throw NA; }
    if (f === "SIERREUR" || f === "SI.NON.DISP") { const v = this.ev(A[0], env), q = x => isE(x) && (f === "SIERREUR" || x.e === "#N/A"); if (isA(v)) return v.map(r => r.map(x => q(x) ? un(this.ev(A[1], env)) : x)); return q(v) ? this.ev(A[1], env) : v; }
    if (f === "LET") { if (A.length % 2 === 0) throw new Faute("LET : des paires nom ; valeur, puis le calcul final."); const e = Object.assign({}, env); for (let i = 0; i < A.length - 1; i += 2) { if (A[i].t !== "nom") throw new Faute("Dans LET, choisis un nom simple comme total ou prix (pas une adresse de cellule)."); e[A[i].n] = this.ev(A[i + 1], e); } return this.ev(A[A.length - 1], e); }
    const args = A.map(a => this.ev(a, env));
    if (S[f]) return lift(D[2], args);
    if (!/^(NB|NBVAL|NB\.|ESTERREUR|ESTNUM|ESTVIDE|ESTTEXTE|SOMME\.|MOYENNE\.|MAX\.|MIN\.)/.test(f)) for (const a of args) if (isE(a)) return a;
    return D[2](...args);
  }
}
/* recopie d'une formule vers une autre cellule (le rôle du $) */
function decale(s, dc, dl) {
  return s.split(/("(?:[^"]|"")*")/).map((p, i) => i % 2 ? p : p.replace(/(?<![\w.À-ÿ$])(\$?)([A-Za-z]{1,2})(\$?)([1-9]\d{0,4})(?![\w.(])/g, (m, a, c, b, l) => { const C = a ? colN(c.toUpperCase()) : colN(c.toUpperCase()) + dc, L = b ? +l : +l + dl; return C < 1 || L < 1 ? "#REF!" : a + colL(C) + b + L; }).replace(/(?<![\w.À-ÿ$:])(\$?)([A-Za-z]{1,2}):(\$?)([A-Za-z]{1,2})(?![\w.(])/g, (m, a, c, b, d) => a + (a ? c : colL(colN(c.toUpperCase()) + dc)) + ":" + b + (b ? d : colL(colN(d.toUpperCase()) + dc)))).join("");
}
const adr = s => { const m = s.match(/^([A-Z]+)(\d+)$/); return [colN(m[1]), +m[2]]; };
const table = s => s.trim().split("\n").map(r => r.split("|").map(c => c.trim()));
const copie = t => t.map(r => [...r]);
function pose(t, c, l, v) { while (t.length < l) t.push([]); while (t[l - 1].length < c) t[l - 1].push(""); t[l - 1][c - 1] = v; }
/* toutes les cellules où la formule est écrite (cible, puis recopie) */
function cibles(ex) { const [a, b] = ex.cible.split(":"), [c1, l1] = adr(a), [c2, l2] = adr(b || a), o = []; for (let l = l1; l <= l2; l++) for (let c = c1; c <= c2; c++) o.push([c, l, c - c1, l - l1]); return o; }
function calcule(ex, formule, brut) {
  const t = copie(brut || ex.t), Z = cibles(ex); for (const [c, l, dc, dl] of Z) pose(t, c, l, decale(formule, dc, dl));
  const f = new Feuille(t); return Z.map(([c, l, dc, dl]) => f.calc(decale(formule, dc, dl)));
}
const egal = (a, b, strict) => {
  if (isA(a) || isA(b)) { a = tab(a); b = tab(b); return a.length === b.length && a.every((r, i) => r.length === b[i].length && r.every((v, j) => egal(v, b[i][j], strict))); }
  if (a === null) a = 0; if (b === null) b = 0;
  if (isE(a) || isE(b)) return isE(a) && isE(b) && a.e === b.e;
  if (typeof a !== typeof b) return false;
  if (typeof a === "number") return Math.abs(a - b) < 1e-7 * Math.max(1, Math.abs(b));
  if (typeof a === "string") return strict ? a === b : sansAcc(a).trim().toLowerCase() === sansAcc(b).trim().toLowerCase();
  return a === b;
};
/* on change les données pour vérifier que la formule marche toujours */
function variante(ex, n) {
  const t = copie(ex.t), Z = new Set(cibles(ex).map(z => z[0] + "," + z[1])), V = ex.var || {}, fixe = ex.fixe || "";
  let g = n * 7919 + 17; const alea = k => (g = (g * 1103515245 + 12345) % 2147483648) % k;
  const C = Math.max(...t.map(r => r.length));
  for (let c = 1; c <= C; c++) { if (fixe === "*" || fixe.includes(colL(c))) continue; const ls = []; for (let l = 2; l <= t.length; l++) { const b = t[l - 1][c - 1]; if (b && b[0] !== "=" && !Z.has(c + "," + l) && !((colL(c) + l) in V)) ls.push(l); } const vs = ls.map(l => t[l - 1][c - 1]); for (let i = vs.length - 1; i > 0; i--) { const j = alea(i + 1); [vs[i], vs[j]] = [vs[j], vs[i]]; } ls.forEach((l, i) => t[l - 1][c - 1] = vs[i]); }
  for (const k in V) { const [c, l] = adr(k); pose(t, c, l, V[k][(n - 1) % V[k].length]); }
  return t;
}
function verifie(ex, src) {
  let a; try { a = calcule(ex, src); } catch (e) { if (e instanceof Faute || e instanceof RangeError) return { ok: false, faute: e instanceof Faute ? e.message : "La formule est trop compliquée." }; throw e; }
  const sol = calcule(ex, ex.sol), bad = a.findIndex((v, i) => !egal(v, sol[i], ex.strict));
  if (bad >= 0) {
    const [c, l] = cibles(ex)[bad], v = a[bad], w = sol[bad], u = colL(c) + l; let m;
    const court = x => isA(x) ? x.length + " ligne" + (x.length > 1 ? "s" : "") + " × " + x[0].length + " colonne" + (x[0].length > 1 ? "s" : "") : montre(x, ex.fmt) || "(vide)";
    if (isE(v)) m = "En " + u + ", Excel répond " + v.e + ". " + (AIDE[v.e] || ""); else if (isA(v) || isA(w)) m = egalTaille(v, w) ? "La taille est bonne, mais le contenu ou l'ordre n'est pas celui attendu." : "Ta formule renvoie " + court(v) + ", on attend " + court(w) + "."; else m = "En " + u + ", ta formule donne " + court(v) + " alors qu'on attend " + court(w) + "."
    if (bad > 0) m += " La première cellule est juste : le problème vient de la recopie. Pense au $.";
    return { ok: false, val: a, msg: m };
  }
  for (let n = 1; n <= 6; n++) { const t = variante(ex, n); let x, y; try { x = calcule(ex, src, t); y = calcule(ex, ex.sol, t); } catch (e) { return { ok: false, val: a, msg: "Le résultat est bon ici, mais la formule casse quand on change les données." }; } const i = x.findIndex((v, k) => !egal(v, y[k], ex.strict)); if (i >= 0) return { ok: false, val: a, msg: "Le résultat est bon avec ces données, mais il devient faux quand elles changent." + (ex.var ? " Teste avec d'autres valeurs en " + Object.keys(ex.var).join(", ") + "." : " Utilise bien les cellules du tableau, sans taper les valeurs à la main.") }; }
  const haut = src.toUpperCase().replace(/"(?:[^"]|"")*"/g, "");
  if (/FAUX\)/.test(ex.sol) && /RECHERCHEV\(/.test(haut) && !/;\s*(FAUX|0)\s*\)/.test(haut)) return { ok: false, val: a, msg: "Le résultat est juste par chance : il manque ;FAUX à la fin de RECHERCHEV, pour chercher la valeur exacte." };
  for (const m of ex.must || []) if (!m.split("|").some(x => haut.includes(x))) return { ok: false, val: a, msg: "Le résultat est juste, bravo ! Mais ici, le but est de t'entraîner avec " + m.split("|").join(" ou ") + "." };
  return { ok: true, val: a };
}
const egalTaille = (a, b) => { a = tab(a); b = tab(b); return a.length === b.length && a[0].length === b[0].length; };
const AIDE = { "#N/A": "La valeur cherchée n'est pas trouvée.", "#VALEUR!": "Tu mélanges du texte et des nombres, ou les plages n'ont pas la même taille.", "#DIV/0!": "C'est une division par zéro (ou par une cellule vide).", "#REF!": "La formule vise une colonne ou une cellule qui n'existe pas.", "#NOM?": "Excel ne connaît pas un mot de la formule.", "#CALC!": "Le filtre ne trouve aucune ligne.", "#NOMBRE!": "Un nombre est impossible ici." };
const AIDEF = {
  SI: "condition ; si vrai ; si faux", "SI.CONDITIONS": "condition1 ; résultat1 ; condition2 ; résultat2 ; …", ET: "condition1 ; condition2 ; …", OU: "condition1 ; condition2 ; …", NON: "condition", SIERREUR: "calcul ; si erreur", "SI.NON.DISP": "calcul ; si #N/A",
  SOMME: "plage", MOYENNE: "plage", MIN: "plage", MAX: "plage", NB: "plage", NBVAL: "plage", "NB.VIDE": "plage", ARRONDI: "nombre ; décimales", "ARRONDI.SUP": "nombre ; décimales", "ARRONDI.INF": "nombre ; décimales", ENT: "nombre", MOD: "nombre ; diviseur", ABS: "nombre", RANG: "nombre ; plage", "GRANDE.VALEUR": "plage ; rang", "PETITE.VALEUR": "plage ; rang",
  "NB.SI": "plage ; critère", "NB.SI.ENS": "plage1 ; critère1 ; plage2 ; critère2 ; …", "SOMME.SI": "plage ; critère ; plage à additionner", "SOMME.SI.ENS": "plage à additionner ; plage1 ; critère1 ; plage2 ; critère2 ; …", "MOYENNE.SI.ENS": "plage à moyenner ; plage1 ; critère1 ; …", SOMMEPROD: "plage1 ; plage2",
  RECHERCHEV: "valeur ; tableau ; n° de colonne ; FAUX", RECHERCHEX: "valeur ; où chercher ; quoi renvoyer ; si absent", INDEX: "plage ; n° de ligne ; n° de colonne", EQUIV: "valeur ; plage ; 0", EQUIVX: "valeur ; plage",
  GAUCHE: "texte ; combien", DROITE: "texte ; combien", STXT: "texte ; début ; combien", NBCAR: "texte", SUPPRESPACE: "texte", MAJUSCULE: "texte", MINUSCULE: "texte", NOMPROPRE: "texte", SUBSTITUE: "texte ; ancien ; nouveau", CHERCHE: "quoi ; texte", CNUM: "texte", TEXTE: "valeur ; format", "TEXTE.AVANT": "texte ; séparateur", "TEXTE.APRES": "texte ; séparateur", CONCAT: "texte1 ; texte2 ; …", "JOINDRE.TEXTE": "séparateur ; VRAI ; plage",
  AUJOURDHUI: "", DATE: "année ; mois ; jour", ANNEE: "date", MOIS: "date", JOUR: "date", JOURSEM: "date ; 2", "NO.SEMAINE.ISO": "date", "FIN.MOIS": "date ; mois à ajouter", "MOIS.DECALER": "date ; mois à ajouter", DATEDIF: "début ; fin ; \"m\"", "NB.JOURS.OUVRES": "début ; fin ; fériés", "SERIE.JOUR.OUVRE": "début ; jours ; fériés",
  FILTRE: "tableau ; condition ; si rien", TRIER: "tableau ; n° de colonne ; 1 ou -1", TRIERPAR: "tableau ; colonne ; 1 ou -1", UNIQUE: "plage", PRENDRE: "tableau ; combien de lignes", CHOISIRCOLS: "tableau ; n° de colonne ; …", SEQUENCE: "lignes", LET: "nom ; valeur ; calcul", ESTVIDE: "cellule", ESTNUM: "valeur", ESTERREUR: "valeur"
};
g.Excel = { Feuille, Faute, Err, lire, fmtDe, montre, lireFormule, decale, adr, colL, colN, table, cibles, calcule, variante, verifie, egal, copie, pose, AIDE, AIDEF, isA, isE, serie };
})(typeof window === "undefined" ? globalThis : window);

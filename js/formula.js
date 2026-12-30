// Moteur de formules du classeur : analyse, évaluation, conversion FR <-> EN.
// Syntaxe française : « ; » sépare les arguments, « , » est la décimale.

export class FErr {
  constructor(code) { this.code = code; }
  toString() { return this.code; }
}

const FR2EN = {
  SOMME: 'SUM', MOYENNE: 'AVERAGE', NB: 'COUNT', NBVAL: 'COUNTA', 'NB.VIDE': 'COUNTBLANK', SI: 'IF', ET: 'AND', OU: 'OR', NON: 'NOT',
  ARRONDI: 'ROUND', 'ARRONDI.SUP': 'ROUNDUP', 'ARRONDI.INF': 'ROUNDDOWN', RACINE: 'SQRT', PUISSANCE: 'POWER',
  CONCATENER: 'CONCATENATE', NBCAR: 'LEN', MAJUSCULE: 'UPPER', MINUSCULE: 'LOWER', GAUCHE: 'LEFT', DROITE: 'RIGHT', STXT: 'MID',
  SUPPRESPACE: 'TRIM', CNUM: 'VALUE', AUJOURDHUI: 'TODAY', MAINTENANT: 'NOW', ANNEE: 'YEAR', MOIS: 'MONTH', JOUR: 'DAY',
  'SOMME.SI': 'SUMIF', 'NB.SI': 'COUNTIF', 'MOYENNE.SI': 'AVERAGEIF', RECHERCHEV: 'VLOOKUP', RECHERCHEH: 'HLOOKUP', EQUIV: 'MATCH',
  SIERREUR: 'IFERROR', MEDIANE: 'MEDIAN', PRODUIT: 'PRODUCT', ENT: 'INT', ECARTYPE: 'STDEV', ALEA: 'RAND',
  'ALEA.ENTRE.BORNES': 'RANDBETWEEN', SOMMEPROD: 'SUMPRODUCT', 'GRANDE.VALEUR': 'LARGE', 'PETITE.VALEUR': 'SMALL', VRAI: 'TRUE', FAUX: 'FALSE',
};
const EN2FR = Object.fromEntries(Object.entries(FR2EN).map(([a, b]) => [b, a]));

export function colName(c) {
  let s = '';
  for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + (c - 1) % 26) + s;
  return s;
}
export function colIdx(s) {
  let n = 0;
  for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
  return n - 1;
}

const DAY = 86400000, EPOCH = Date.UTC(1899, 11, 30);
export const dateToSerial = d => Math.floor((Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()) - EPOCH) / DAY);
export const serialToDate = n => new Date(EPOCH + Math.floor(n) * DAY);
const todaySerial = () => { const d = new Date(); return Math.floor((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - EPOCH) / DAY); };

export function tokenize(src, loc = 'fr') {
  const toks = [], n = src.length;
  const numRe = loc === 'fr' ? /^\d+(?:[.,]\d+)?(?:[eE][+-]?\d+)?/ : /^\d+(?:\.\d+)?(?:[eE][+-]?\d+)?/;
  let i = 0;
  while (i < n) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    const rest = src.slice(i);
    let m;
    const push = (t, len) => { t.s = i; t.e = i + len; toks.push(t); i += len; };
    if (ch === '"') {
      let j = i + 1, s = '';
      for (; j < n; j++) {
        if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j++; continue; } break; }
        s += src[j];
      }
      if (j >= n) throw new FErr('#NOM?');
      push({ t: 'str', v: s }, j + 1 - i);
    } else if ((m = numRe.exec(rest))) push({ t: 'num', v: parseFloat(m[0].replace(',', '.')) }, m[0].length);
    else if ((m = /^'([^']+)'!/.exec(rest)) || (m = /^([A-Za-zÀ-ÿ_][\wÀ-ÿ.]*)!/.exec(rest))) push({ t: 'sheet', v: m[1] }, m[0].length);
    else if ((m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\wÀ-ÿ.(])/.exec(rest))) push({ t: 'ref', ac: !!m[1], c: colIdx(m[2]), ar: !!m[3], r: +m[4] - 1 }, m[0].length);
    else if ((m = /^[A-Za-zÀ-ÿ_][\wÀ-ÿ.]*/.exec(rest))) push({ t: 'name', v: m[0].toUpperCase() }, m[0].length);
    else if ((m = /^(<=|>=|<>|[-+*\/^&=<>%])/.exec(rest))) push({ t: 'op', v: m[0] }, m[0].length);
    else if (ch === '(') push({ t: 'lp' }, 1);
    else if (ch === ')') push({ t: 'rp' }, 1);
    else if (ch === ':') push({ t: 'colon' }, 1);
    else if (ch === ',' || (ch === ';' && loc === 'fr')) push({ t: 'sep' }, 1);
    else throw new FErr('#NOM?');
  }
  return toks;
}

export function parse(src, loc = 'fr') {
  const t = tokenize(src, loc);
  let p = 0;
  const peek = () => t[p], next = () => t[p++];
  const isOp = ops => t[p] && t[p].t === 'op' && ops.includes(t[p].v);
  const bin = (sub, ops) => () => { let l = sub(); while (isOp(ops)) { const o = next().v; l = { k: 'bin', o, l, r: sub() }; } return l; };
  function refOrRange(a, sheet) {
    if (peek() && peek().t === 'colon') {
      next();
      const b = next();
      if (!b || b.t !== 'ref') throw new FErr('#REF!');
      return { k: 'range', sheet, c1: Math.min(a.c, b.c), r1: Math.min(a.r, b.r), c2: Math.max(a.c, b.c), r2: Math.max(a.r, b.r) };
    }
    return { k: 'ref', sheet, c: a.c, r: a.r };
  }
  function prim() {
    const k = next();
    if (!k) throw new FErr('#NOM?');
    if (k.t === 'num') return { k: 'val', v: k.v };
    if (k.t === 'str') return { k: 'val', v: k.v };
    if (k.t === 'lp') { const e = cmp(); const c = next(); if (!c || c.t !== 'rp') throw new FErr('#NOM?'); return e; }
    if (k.t === 'sheet') { const r = next(); if (!r || r.t !== 'ref') throw new FErr('#REF!'); return refOrRange(r, k.v); }
    if (k.t === 'ref') return refOrRange(k, null);
    if (k.t === 'name') {
      const nm = FR2EN[k.v] || k.v;
      if (peek() && peek().t === 'lp') {
        next();
        const args = [];
        if (peek() && peek().t === 'rp') next();
        else for (;;) {
          args.push(cmp());
          const s = next();
          if (!s) throw new FErr('#NOM?');
          if (s.t === 'rp') break;
          if (s.t !== 'sep') throw new FErr('#NOM?');
        }
        return { k: 'fn', n: nm, args };
      }
      if (nm === 'TRUE') return { k: 'val', v: true };
      if (nm === 'FALSE') return { k: 'val', v: false };
    }
    throw new FErr('#NOM?');
  }
  const post = () => { let a = prim(); while (isOp(['%'])) { next(); a = { k: 'pct', a }; } return a; };
  const un = () => { if (isOp(['-', '+'])) { const o = next().v; const a = un(); return o === '-' ? { k: 'neg', a } : a; } return post(); };
  const pow = bin(un, ['^']);
  const mul = bin(pow, ['*', '/']);
  const add = bin(mul, ['+', '-']);
  const cat = bin(add, ['&']);
  const cmp = bin(cat, ['=', '<>', '<', '>', '<=', '>=']);
  const ast = cmp();
  if (p < t.length) throw new FErr('#NOM?');
  return ast;
}

// ---- Valeurs ----
const chk = v => { if (v instanceof FErr) throw v; return v; };
const sc = v => chk(v && v.range ? (v.rows[0] ? v.rows[0][0] ?? null : null) : v);
function num(v) {
  chk(v);
  if (v == null || v === '') return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const x = Number(String(v).trim().replace(',', '.'));
  if (isNaN(x)) throw new FErr('#VALEUR!');
  return x;
}
export function str(v) {
  chk(v);
  if (v == null) return '';
  if (typeof v === 'number') return String(+v.toPrecision(12)).replace('.', ',');
  if (typeof v === 'boolean') return v ? 'VRAI' : 'FAUX';
  return String(v);
}
const truthy = v => { chk(v); if (typeof v === 'string') { const u = v.toUpperCase(); if (u === 'VRAI' || u === 'TRUE') return true; if (u === 'FAUX' || u === 'FALSE' || u === '') return false; throw new FErr('#VALEUR!'); } return !!v; };
const rank = v => typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;
function cmpv(a, b) {
  if (a == null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b == null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (typeof a === 'string') return a.localeCompare(b, 'fr', { sensitivity: 'accent' });
  return a < b ? -1 : a > b ? 1 : 0;
}
const flat = args => { const out = []; for (const a of args) { if (a && a.range) for (const r of a.rows) for (const v of r) out.push(chk(v)); else out.push(chk(a)); } return out; };
const nums = args => { const out = []; for (const a of args) { if (a && a.range) { for (const r of a.rows) for (const v of r) { chk(v); if (typeof v === 'number') out.push(v); } } else if (a != null) out.push(num(a)); } return out; };
const grid = a => a && a.range ? a.rows : [[chk(a)]];
function criteria(c) {
  c = sc(c);
  if (typeof c === 'string') {
    const m = /^(<=|>=|<>|<|>|=)(.*)$/.exec(c);
    if (m) {
      const raw = m[2].trim(), x = Number(raw.replace(',', '.'));
      const t = raw !== '' && !isNaN(x) ? x : raw;
      const op = m[1];
      return v => {
        if (v == null && typeof t === 'number') return op === '<>';
        const d = cmpv(v, t), same = rank(v ?? t) === rank(t);
        return op === '=' ? d === 0 : op === '<>' ? d !== 0 : same && (op === '<' ? d < 0 : op === '>' ? d > 0 : op === '<=' ? d <= 0 : d >= 0);
      };
    }
    const x = Number(c.replace(',', '.'));
    if (c !== '' && !isNaN(x)) return v => v === x;
  }
  return v => v != null && cmpv(v, c) === 0;
}
function condAgg(args, kind) {
  const rng = grid(args[0]), test = criteria(args[1]), src = args[2] !== undefined ? grid(args[2]) : rng;
  let sum = 0, n = 0;
  rng.forEach((row, i) => row.forEach((v, j) => {
    if (!test(v)) return;
    n++;
    const x = src[i] ? src[i][j] : null;
    if (typeof x === 'number') sum += x;
  }));
  if (kind === 'count') return n;
  if (kind === 'avg') { if (!n) throw new FErr('#DIV/0!'); return sum / n; }
  return sum;
}
function lookup(args, vertical) {
  const key = sc(args[0]), tbl = grid(args[1]), idx = Math.floor(num(sc(args[2]))) - 1;
  const approx = args[3] === undefined ? true : truthy(sc(args[3]));
  const len = vertical ? tbl.length : (tbl[0] || []).length;
  const at = i => vertical ? tbl[i][0] : tbl[0][i];
  let hit = -1;
  for (let i = 0; i < len; i++) {
    const v = at(i);
    if (v == null) continue;
    const d = rank(v) === rank(key) ? cmpv(v, key) : NaN;
    if (d === 0) { hit = i; break; }
    if (approx && d < 0) hit = i;
    else if (approx && d > 0) break;
  }
  if (hit < 0) throw new FErr('#N/A');
  const out = vertical ? tbl[hit][idx] : (tbl[idx] || [])[hit];
  if (out === undefined) throw new FErr('#REF!');
  return out;
}
const rnd = (x, d, f) => { const k = Math.pow(10, d); return f(+(Math.abs(x) * k).toPrecision(12)) / k * Math.sign(x) || 0; };
const need = (v, code = '#NOMBRE!') => { if (!isFinite(v)) throw new FErr(code); return v; };

const FN = {
  SUM: a => nums(a).reduce((x, y) => x + y, 0),
  PRODUCT: a => nums(a).reduce((x, y) => x * y, 1),
  AVERAGE: a => { const n = nums(a); if (!n.length) throw new FErr('#DIV/0!'); return n.reduce((x, y) => x + y, 0) / n.length; },
  MEDIAN: a => { const n = nums(a).sort((x, y) => x - y); if (!n.length) throw new FErr('#NOMBRE!'); const m = n.length >> 1; return n.length % 2 ? n[m] : (n[m - 1] + n[m]) / 2; },
  STDEV: a => { const n = nums(a); if (n.length < 2) throw new FErr('#DIV/0!'); const m = n.reduce((x, y) => x + y, 0) / n.length; return Math.sqrt(n.reduce((s, x) => s + (x - m) ** 2, 0) / (n.length - 1)); },
  MIN: a => { const n = nums(a); return n.length ? Math.min(...n) : 0; },
  MAX: a => { const n = nums(a); return n.length ? Math.max(...n) : 0; },
  LARGE: a => { const n = nums([a[0]]).sort((x, y) => y - x), k = num(sc(a[1])); if (k < 1 || k > n.length) throw new FErr('#NOMBRE!'); return n[k - 1]; },
  SMALL: a => { const n = nums([a[0]]).sort((x, y) => x - y), k = num(sc(a[1])); if (k < 1 || k > n.length) throw new FErr('#NOMBRE!'); return n[k - 1]; },
  COUNT: a => nums(a.filter(x => x && x.range || typeof x === 'number')).length,
  COUNTA: a => flat(a).filter(v => v != null && v !== '').length,
  COUNTBLANK: a => flat(a).filter(v => v == null || v === '').length,
  SUMPRODUCT: a => { const g = a.map(grid); let s = 0; g[0].forEach((row, i) => row.forEach((_, j) => { let p = 1; for (const m of g) { const v = m[i] ? m[i][j] : null; p *= typeof v === 'number' ? v : 0; } s += p; })); return s; },
  ROUND: a => rnd(num(sc(a[0])), a[1] === undefined ? 0 : num(sc(a[1])), Math.round),
  ROUNDUP: a => rnd(num(sc(a[0])), a[1] === undefined ? 0 : num(sc(a[1])), Math.ceil),
  ROUNDDOWN: a => rnd(num(sc(a[0])), a[1] === undefined ? 0 : num(sc(a[1])), Math.floor),
  INT: a => Math.floor(num(sc(a[0]))),
  ABS: a => Math.abs(num(sc(a[0]))),
  SQRT: a => need(Math.sqrt(num(sc(a[0])))),
  POWER: a => need(Math.pow(num(sc(a[0])), num(sc(a[1])))),
  MOD: a => { const x = num(sc(a[0])), y = num(sc(a[1])); if (y === 0) throw new FErr('#DIV/0!'); return x - y * Math.floor(x / y); },
  PI: () => Math.PI,
  EXP: a => Math.exp(num(sc(a[0]))),
  LN: a => need(Math.log(num(sc(a[0])))),
  LOG: a => need(Math.log(num(sc(a[0]))) / Math.log(a[1] === undefined ? 10 : num(sc(a[1])))),
  LOG10: a => need(Math.log10(num(sc(a[0])))),
  SIN: a => Math.sin(num(sc(a[0]))), COS: a => Math.cos(num(sc(a[0]))), TAN: a => Math.tan(num(sc(a[0]))),
  RAND: () => Math.random(),
  RANDBETWEEN: a => { const lo = Math.ceil(num(sc(a[0]))), hi = Math.floor(num(sc(a[1]))); return lo + Math.floor(Math.random() * (hi - lo + 1)); },
  AND: a => flat(a).filter(v => v != null).every(truthy),
  OR: a => flat(a).filter(v => v != null).some(truthy),
  NOT: a => !truthy(sc(a[0])),
  TRUE: () => true, FALSE: () => false,
  CONCATENATE: a => flat(a).map(str).join(''),
  CONCAT: a => flat(a).map(str).join(''),
  LEN: a => str(sc(a[0])).length,
  UPPER: a => str(sc(a[0])).toUpperCase(),
  LOWER: a => str(sc(a[0])).toLowerCase(),
  TRIM: a => str(sc(a[0])).trim().replace(/ +/g, ' '),
  LEFT: a => str(sc(a[0])).slice(0, a[1] === undefined ? 1 : num(sc(a[1]))),
  RIGHT: a => { const s = str(sc(a[0])), n = a[1] === undefined ? 1 : num(sc(a[1])); return n <= 0 ? '' : s.slice(-n); },
  MID: a => { const st = num(sc(a[1])); if (st < 1) throw new FErr('#VALEUR!'); return str(sc(a[0])).substr(st - 1, num(sc(a[2]))); },
  VALUE: a => num(sc(a[0])),
  TODAY: () => todaySerial(),
  NOW: () => { const d = new Date(); return todaySerial() + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400; },
  DATE: a => dateToSerial(new Date(Date.UTC(num(sc(a[0])), num(sc(a[1])) - 1, num(sc(a[2]))))),
  YEAR: a => serialToDate(num(sc(a[0]))).getUTCFullYear(),
  MONTH: a => serialToDate(num(sc(a[0]))).getUTCMonth() + 1,
  DAY: a => serialToDate(num(sc(a[0]))).getUTCDate(),
  SUMIF: a => condAgg(a, 'sum'),
  COUNTIF: a => condAgg(a, 'count'),
  AVERAGEIF: a => condAgg(a, 'avg'),
  VLOOKUP: a => lookup(a, true),
  HLOOKUP: a => lookup(a, false),
  MATCH: a => {
    const key = sc(a[0]), g = grid(a[1]), list = g.length === 1 ? g[0] : g.map(r => r[0]), type = a[2] === undefined ? 1 : num(sc(a[2]));
    let hit = -1;
    for (let i = 0; i < list.length; i++) {
      const v = list[i];
      if (v == null || rank(v) !== rank(key)) continue;
      const d = cmpv(v, key);
      if (d === 0) { hit = i; break; }
      if ((type > 0 && d < 0) || (type < 0 && d > 0)) hit = i;
    }
    if (hit < 0) throw new FErr('#N/A');
    return hit + 1;
  },
  INDEX: a => {
    const g = grid(a[0]); let r = num(sc(a[1])), c = a[2] === undefined ? 1 : num(sc(a[2]));
    if (g.length === 1 && a[2] === undefined) { c = r; r = 1; }
    const v = (g[r - 1] || [])[c - 1];
    if (v === undefined) throw new FErr('#REF!');
    return v;
  },
};
export const FUNCTION_NAMES = Object.keys(FN).concat('IF', 'IFERROR').map(n => EN2FR[n] || n).sort();

// env = { cell(sheet|null, c, r) -> valeur, bounds(sheet|null) -> {c, r} dernière cellule utilisée }
export function evaluate(ast, env) {
  const ev = n => {
    switch (n.k) {
      case 'val': return n.v;
      case 'ref': return env.cell(n.sheet, n.c, n.r);
      case 'range': {
        const b = env.bounds(n.sheet), rows = [];
        for (let r = n.r1; r <= Math.min(n.r2, Math.max(b.r, n.r1)); r++) {
          const row = [];
          for (let c = n.c1; c <= Math.min(n.c2, Math.max(b.c, n.c1)); c++) row.push(env.cell(n.sheet, c, r));
          rows.push(row);
        }
        return { range: true, rows };
      }
      case 'neg': return -num(sc(ev(n.a)));
      case 'pct': return num(sc(ev(n.a))) / 100;
      case 'bin': {
        const a = sc(ev(n.l)), b = sc(ev(n.r));
        switch (n.o) {
          case '+': return num(a) + num(b);
          case '-': return num(a) - num(b);
          case '*': return num(a) * num(b);
          case '/': { const d = num(b); if (d === 0) throw new FErr('#DIV/0!'); return num(a) / d; }
          case '^': return need(Math.pow(num(a), num(b)));
          case '&': return str(a) + str(b);
          case '=': return cmpv(a, b) === 0;
          case '<>': return cmpv(a, b) !== 0;
          case '<': return cmpv(a, b) < 0;
          case '>': return cmpv(a, b) > 0;
          case '<=': return cmpv(a, b) <= 0;
          case '>=': return cmpv(a, b) >= 0;
        }
        throw new FErr('#NOM?');
      }
      case 'fn': {
        const A = n.args;
        if (n.n === 'IF') {
          if (!A.length) throw new FErr('#VALEUR!');
          return truthy(sc(ev(A[0]))) ? (A[1] ? ev(A[1]) : true) : (A[2] ? ev(A[2]) : false);
        }
        if (n.n === 'IFERROR') {
          try { return sc(ev(A[0])); } catch (e) { if (e instanceof FErr) return A[1] ? ev(A[1]) : ''; throw e; }
        }
        const f = FN[n.n];
        if (!f) throw new FErr('#NOM?');
        return f(A.map(ev));
      }
    }
    throw new FErr('#NOM?');
  };
  return ev(ast);
}

const refText = t => (t.ac ? '$' : '') + colName(t.c) + (t.ar ? '$' : '') + (t.r + 1);

// Réécrit les références d'une formule. fn(ref, nomFeuille|null) -> {c, r} | null (#REF!) | undefined (inchangé)
export function shiftRefs(src, fn) {
  let toks;
  try { toks = tokenize(src, 'fr'); } catch { return src; }
  let out = '', pos = 0;
  toks.forEach((t, i) => {
    out += src.slice(pos, t.s);
    pos = t.e;
    if (t.t !== 'ref') { out += src.slice(t.s, t.e); return; }
    const sheet = toks[i - 1] && toks[i - 1].t === 'sheet' && toks[i - 1].e === t.s ? toks[i - 1].v : null;
    const r = fn(t, sheet);
    if (r === undefined) out += src.slice(t.s, t.e);
    else if (r === null || r.c < 0 || r.r < 0) out += '#REF!';
    else out += refText({ ...t, c: r.c, r: r.r });
  });
  return out + src.slice(pos);
}

// Conversion de syntaxe entre la version française (affichée) et anglaise (fichiers .xlsx).
export function convertFormula(src, from, to) {
  let toks;
  try { toks = tokenize(src, from); } catch { return src; }
  let out = '', pos = 0;
  for (const t of toks) {
    out += src.slice(pos, t.s);
    pos = t.e;
    if (t.t === 'num') out += to === 'fr' ? String(t.v).replace('.', ',') : String(t.v);
    else if (t.t === 'name') out += (to === 'en' ? FR2EN[t.v] : EN2FR[t.v]) || t.v;
    else if (t.t === 'sep') out += to === 'fr' ? ';' : ',';
    else out += src.slice(t.s, t.e);
  }
  return out + src.slice(pos);
}

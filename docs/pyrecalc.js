"use strict";
/* pyrecalc.js — browser port of the pyrecalc formula evaluator.
 *
 * Mirrors src/pyrecalc (parser.py + evaluator.py) for the shipped
 * function set. Excel errors are represented as { err: "#DIV/0!" }
 * style objects via the ERR() factory; check with isErr().
 * Parity with the Python package is verified by tools/parity.mjs.
 */
(function (root, factory) {
  const api = factory();
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  root.Pyrecalc = api;
})(typeof self !== "undefined" ? self : this, function () {

  const ERR = (code) => ({ __excelError: code });
  const isErr = (v) => v !== null && typeof v === "object" && "__excelError" in v;
  const DIV0 = ERR("#DIV/0!"), NA = ERR("#N/A"), NAME = ERR("#NAME?"),
        REF = ERR("#REF!"), VALUE = ERR("#VALUE!"), NUM = ERR("#NUM!");

  // ---- tokenizer / parser (mirrors parser.py) -------------------------
  const TOKEN_RE = /\s*(?:(\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?|("(?:[^"]|"")*")|('(?:[^']|'')*')|(\$?[A-Za-z]{1,3}\$?\d+)|(<>|<=|>=|[+\-*/^&=<>(),:!%])|([A-Za-z_\\][A-Za-z0-9_.]*))/y;
  const CELL_RE = /^\$?[A-Za-z]{1,3}\$?\d+$/;

  function tokenize(src) {
    const toks = []; let pos = 0;
    while (pos < src.length) {
      TOKEN_RE.lastIndex = pos;
      const m = TOKEN_RE.exec(src);
      if (!m || m.index !== pos) throw new Error("cannot tokenize at " + JSON.stringify(src.slice(pos, pos + 10)));
      pos = TOKEN_RE.lastIndex;
      const kinds = ["number", "string", "quoted_sheet", "cell", "op", "ident"];
      for (let k = 0; k < kinds.length; k++) if (m[k + 1] !== undefined) { toks.push({ kind: kinds[k], text: m[k + 1] }); break; }
    }
    toks.push({ kind: "eof", text: "" });
    return toks;
  }
  const normRef = (t) => t.replace(/\$/g, "").toUpperCase();

  function parse(src) {
    const toks = tokenize(src.trim()); let i = 0;
    const peek = (a = 0) => toks[Math.min(i + a, toks.length - 1)];
    const next = () => toks[i++];
    const isOp = (t, s) => t.kind === "op" && t.text === s;
    function expectOp(s) { const t = next(); if (!isOp(t, s)) throw new Error("expected " + s + ", got " + t.text); }
    function parseExpr() { return parseComparison(); }
    function parseComparison() {
      let node = parseConcat();
      while (peek().kind === "op" && ["=", "<>", "<", "<=", ">", ">="].includes(peek().text)) { const op = next().text; node = ["binop", op, node, parseConcat()]; }
      return node;
    }
    function parseConcat() { let n = parseAddSub(); while (isOp(peek(), "&")) { next(); n = ["binop", "&", n, parseAddSub()]; } return n; }
    function parseAddSub() { let n = parseMulDiv(); while (peek().kind === "op" && ["+", "-"].includes(peek().text)) { const op = next().text; n = ["binop", op, n, parseMulDiv()]; } return n; }
    function parseMulDiv() { let n = parsePower(); while (peek().kind === "op" && ["*", "/"].includes(peek().text)) { const op = next().text; n = ["binop", op, n, parsePower()]; } return n; }
    function parsePower() { let n = parseUnary(); while (isOp(peek(), "^")) { next(); n = ["binop", "^", n, parseUnary()]; } return n; }
    function parseUnary() { const t = peek(); if (t.kind === "op" && ["+", "-"].includes(t.text)) { next(); return ["unary", t.text, parseUnary()]; } return parsePostfix(); }
    function parsePostfix() { let n = parsePrimary(); while (isOp(peek(), "%")) { next(); n = ["percent", n]; } return n; }
    function maybeRange(sheet, start) {
      if (isOp(peek(), ":")) { next(); const e = next(); if (!["ident", "cell"].includes(e.kind) || !CELL_RE.test(e.text)) throw new Error("bad range end"); return ["range", sheet, start, normRef(e.text)]; }
      return ["ref", sheet, start];
    }
    function parseIdentLike(tok) {
      if (isOp(peek(), "!")) {
        next();
        const sheet = tok.kind === "quoted_sheet" ? tok.text.slice(1, -1).replace(/''/g, "'") : tok.text;
        const rt = next();
        if (!["ident", "cell"].includes(rt.kind) || !CELL_RE.test(rt.text)) throw new Error("bad ref after !");
        return maybeRange(sheet, normRef(rt.text));
      }
      if (tok.kind === "quoted_sheet") throw new Error("quoted sheet must be followed by !");
      const upper = tok.text.toUpperCase();
      if (upper === "TRUE") return ["bool", true];
      if (upper === "FALSE") return ["bool", false];
      if (isOp(peek(), "(")) {
        next(); const args = [];
        if (!isOp(peek(), ")")) { args.push(parseExpr()); while (isOp(peek(), ",")) { next(); args.push(parseExpr()); } }
        expectOp(")"); return ["call", upper, args];
      }
      if (CELL_RE.test(tok.text)) return maybeRange(null, normRef(tok.text));
      return ["name", upper];
    }
    function parsePrimary() {
      const tok = next();
      if (tok.kind === "number") return ["num", parseFloat(tok.text)];
      if (tok.kind === "string") return ["str", tok.text.slice(1, -1).replace(/""/g, '"')];
      if (isOp(tok, "(")) { const n = parseExpr(); expectOp(")"); return n; }
      if (["ident", "quoted_sheet", "cell"].includes(tok.kind)) return parseIdentLike(tok);
      throw new Error("unexpected token " + tok.text);
    }
    const node = parseExpr();
    if (peek().kind !== "eof") throw new Error("trailing input at " + peek().text);
    return node;
  }

  // ---- evaluator (mirrors evaluator.py) -------------------------------
  const isNum = (v) => typeof v === "number";
  function toNum(v) {
    if (isErr(v)) return v;
    if (v === null || v === undefined) return 0;
    if (typeof v === "boolean") return v ? 1 : 0;
    if (isNum(v)) return v;
    if (typeof v === "string") { const n = parseFloat(v.trim()); return v.trim() !== "" && !Number.isNaN(n) && String(n) === v.trim().replace(/^\+/, "") || (!Number.isNaN(n) && v.trim() !== "") ? (Number.isNaN(n) ? VALUE : n) : VALUE; }
    return VALUE;
  }
  function toText(v) {
    if (isErr(v)) return v;
    if (v === null || v === undefined) return "";
    if (typeof v === "boolean") return v ? "TRUE" : FALSE0();
    if (isNum(v)) return Number.isInteger(v) ? String(v) : String(v);
    return String(v);
  }
  function FALSE0() { return "FALSE"; }

  const VALUE_NUM_RE = /^(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?(?:[eE][+-]?\d+)?$|^\.\d+(?:[eE][+-]?\d+)?$/;
  const MONTHS_FULL = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  const MONTHS_ABBR = MONTHS_FULL.map((m) => m.slice(0, 3));
  function valueFromText(v) {
    if (isNum(v)) return v;
    if (typeof v !== "string") return VALUE;
    let s = v.trim(); if (s === "") return VALUE;
    let neg = false;
    if (s.startsWith("(") && s.endsWith(")")) { neg = true; s = s.slice(1, -1).trim(); }
    const pct = s.endsWith("%"); if (pct) s = s.slice(0, -1).trim();
    if ("$€£¥".includes(s.charAt(0))) s = s.slice(1).trim();
    let sign = neg ? -1 : 1;
    if (s.charAt(0) === "+" || s.charAt(0) === "-") { if (s.charAt(0) === "-") sign = -sign; s = s.slice(1); }
    if (!VALUE_NUM_RE.test(s)) return VALUE;
    const out = parseFloat(s.replace(/,/g, "")) * sign;
    return pct ? out / 100 : out;
  }
  function roundHalfAway(x, places) { const f = Math.pow(10, places); return Math.floor(Math.abs(x) * f + 0.5) / f * (x >= 0 ? 1 : -1); }
  const MONTH_LOOKUP = {};
  MONTHS_FULL.forEach((n, i) => { MONTH_LOOKUP[n.toLowerCase()] = i + 1; MONTH_LOOKUP[n.slice(0, 3).toLowerCase()] = i + 1; });
  const DATE_ISO_RE = /^(\d{4})-(\d{1,2})-(\d{1,2})$/;
  const DATE_MDY_RE = /^(\d{1,2})([/-])(\d{1,2})\2(\d{2,4})$/;
  const DATE_DMONY_RE = /^(\d{1,2})[-\s]([A-Za-z]+)[-\s](\d{2,4})$/;
  const DATE_MONDY_RE = /^([A-Za-z]+)\s+(\d{1,2}),?\s+(\d{2,4})$/;
  const TIME_TAIL_RE = /\s+(\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?\s*(?:[AaPp][Mm])?)$/;
  const TIME_RE = /^(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?\s*([AaPp][Mm])?$/;
  function makeDate(y, m, d) {
    if (y < 100) y += y <= 29 ? 2000 : 1900;
    const out = new Date(Date.UTC(y, m - 1, d));
    if (out.getUTCFullYear() !== y || out.getUTCMonth() !== m - 1 || out.getUTCDate() !== d) return null;
    return out.getTime() >= Date.UTC(1900, 0, 1) ? out : null;
  }
  function parseDateText(s) {
    let m = DATE_ISO_RE.exec(s);
    if (m) return makeDate(+m[1], +m[2], +m[3]);
    m = DATE_MDY_RE.exec(s);
    if (m) return makeDate(+m[4], +m[1], +m[3]);
    m = DATE_DMONY_RE.exec(s);
    if (m) { const mon = MONTH_LOOKUP[m[2].toLowerCase()]; return mon ? makeDate(+m[3], mon, +m[1]) : null; }
    m = DATE_MONDY_RE.exec(s);
    if (m) { const mon = MONTH_LOOKUP[m[1].toLowerCase()]; return mon ? makeDate(+m[3], mon, +m[2]) : null; }
    return null;
  }
  function parseTimeText(s) {
    const m = TIME_RE.exec(s);
    if (!m) return null;
    let h = +m[1]; const mi = +m[2];
    const sec = m[3] ? +m[3] : 0;
    const frac = m[4] ? parseFloat("0." + m[4]) : 0;
    if (mi > 59 || sec > 59) return null;
    if (m[5]) {
      if (h < 1 || h > 12) return null;
      h = m[5].toLowerCase() === "pm" ? h % 12 + 12 : h % 12;
    } else if (h > 23) return null;
    return h * 3600 + mi * 60 + sec + frac;
  }
  function splitDatetime(s) {
    const m = TIME_TAIL_RE.exec(s);
    return m ? [s.slice(0, m.index).trim(), m[1].trim()] : null;
  }
  function datevalueFromText(v) {
    if (typeof v !== "string") return VALUE;
    const s = v.trim(); if (s === "") return VALUE;
    let d = parseDateText(s);
    if (d === null) {
      const split = splitDatetime(s);
      if (split && parseTimeText(split[1]) !== null) d = parseDateText(split[0]);
    }
    return d === null ? VALUE : dateToSerial(d);
  }
  function timevalueFromText(v) {
    if (typeof v !== "string") return VALUE;
    const s = v.trim(); if (s === "") return VALUE;
    let t = parseTimeText(s);
    if (t === null) {
      const split = splitDatetime(s);
      if (split && parseDateText(split[0]) !== null) t = parseTimeText(split[1]);
    }
    return t === null ? VALUE : t / 86400;
  }
  // Excel serial convention (shared with TEXT): serial 0 = 1899-12-30 UTC.
  const EPOCH_MS = Date.UTC(1899, 11, 30);
  const DAY_MS = 86400000;
  function serialToDate(v) {
    if (!isNum(v)) return VALUE;
    const n = Math.trunc(v);
    if (n < 0) return NUM;
    return new Date(EPOCH_MS + n * DAY_MS);
  }
  function dateToSerial(d) { return Math.round((d.getTime() - EPOCH_MS) / DAY_MS); }
  function shiftMonths(d, months) {
    const total = d.getUTCFullYear() * 12 + d.getUTCMonth() + months;
    const y = Math.floor(total / 12), m = total - y * 12;
    const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
    return new Date(Date.UTC(y, m, Math.min(d.getUTCDate(), last)));
  }
  function datedif(a, b, unit) {
    if (b < a) return NUM;
    const u = String(unit).toUpperCase();
    if (u === "D") return Math.round((b - a) / DAY_MS);
    let years = b.getUTCFullYear() - a.getUTCFullYear()
      - ((b.getUTCMonth() < a.getUTCMonth()
        || (b.getUTCMonth() === a.getUTCMonth() && b.getUTCDate() < a.getUTCDate())) ? 1 : 0);
    if (u === "Y") return years;
    const monthsTotal = (b.getUTCFullYear() - a.getUTCFullYear()) * 12
      + (b.getUTCMonth() - a.getUTCMonth()) - (b.getUTCDate() < a.getUTCDate() ? 1 : 0);
    if (u === "M") return monthsTotal;
    if (u === "YM") return monthsTotal - years * 12;
    if (u === "YD") {
      let anchor = shiftMonths(a, years * 12);
      if (anchor > b) { years -= 1; anchor = shiftMonths(a, years * 12); }
      return Math.round((b - anchor) / DAY_MS);
    }
    if (u === "MD") return Math.round((b - shiftMonths(a, monthsTotal)) / DAY_MS);
    return VALUE;
  }
  function weeknum(d, rtype) {
    if (rtype === 21) {
      const thu = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
      const day = (thu.getUTCDay() + 6) % 7;
      thu.setUTCDate(thu.getUTCDate() - day + 3);
      const firstThu = new Date(Date.UTC(thu.getUTCFullYear(), 0, 4));
      const fday = (firstThu.getUTCDay() + 6) % 7;
      firstThu.setUTCDate(firstThu.getUTCDate() - fday + 3);
      return 1 + Math.round((thu - firstThu) / (7 * DAY_MS));
    }
    const starts = {1: 6, 2: 0, 11: 0, 12: 1, 13: 2, 14: 3, 15: 4, 16: 5, 17: 6};
    if (!(rtype in starts)) return NUM;
    const jan1 = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
    const janMon0 = (jan1.getUTCDay() + 6) % 7;
    const offset = (janMon0 - starts[rtype] + 7) % 7;
    const doy = Math.round((d - jan1) / DAY_MS);
    return Math.floor((doy + offset) / 7) + 1;
  }
  function isoWeek(d) { return weeknum(d, 21); }
  function isFebLast(d) {
    return d.getUTCMonth() === 1
      && new Date(d.getTime() + DAY_MS).getUTCMonth() === 2;
  }
  function days360(a, b, european) {
    let d1 = a.getUTCDate(), d2 = b.getUTCDate();
    let m1 = a.getUTCMonth() + 1, y1 = a.getUTCFullYear();
    let m2 = b.getUTCMonth() + 1, y2 = b.getUTCFullYear();
    if (european) { d1 = Math.min(d1, 30); d2 = Math.min(d2, 30); }
    else {
      const startFebLast = isFebLast(a);
      if (d1 === 31 || startFebLast) d1 = 30;
      if (isFebLast(b) && startFebLast) d2 = 30;
      else if (d2 === 31) {
        if (d1 < 30) { d2 = 1; m2 += 1; if (m2 === 13) { m2 = 1; y2 += 1; } }
        else d2 = 30;
      }
    }
    return (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1);
  }
  function yearfrac(a, b, basis) {
    if (b < a) return NUM;
    if (basis === 0) return days360(a, b, false) / 360;
    if (basis === 4) return days360(a, b, true) / 360;
    const actual = Math.round((b - a) / DAY_MS);
    if (basis === 2) return actual / 360;
    if (basis === 3) return actual / 365;
    if (basis === 1) {
      let total = 0, d = a;
      while (d < b) {
        const nxt = new Date(Math.min(b.getTime(), Date.UTC(d.getUTCFullYear() + 1, 0, 1)));
        const yearDays = Math.round((Date.UTC(d.getUTCFullYear() + 1, 0, 1) - Date.UTC(d.getUTCFullYear(), 0, 1)) / DAY_MS);
        total += Math.round((nxt - d) / DAY_MS) / yearDays;
        d = nxt;
      }
      return total;
    }
    return NUM;
  }
  function couponPeriod(settle, maturity, freq) {
    const step = 12 / freq;
    let nxt = maturity, count = 0;
    while (nxt > settle) {
      count += 1;
      const prev = shiftMonths(maturity, -step * count);
      if (prev <= settle) return [prev, nxt, count];
      nxt = prev;
    }
    return [maturity, maturity, 0];
  }
  function coup(settle, maturity, freq, basis, kind) {
    if (maturity <= settle || ![1, 2, 4].includes(freq) || basis < 0 || basis > 4) return NUM;
    const [prev, nxt, count] = couponPeriod(settle, maturity, freq);
    if (kind === "COUPNUM") return count;
    if (kind === "COUPPCD") return dateToSerial(prev);
    if (kind === "COUPNCD") return dateToSerial(nxt);
    let period, bs, nc;
    if (basis === 1) {
      period = Math.round((nxt - prev) / DAY_MS);
      bs = Math.round((settle - prev) / DAY_MS);
      nc = Math.round((nxt - settle) / DAY_MS);
    } else {
      const euro = basis === 4;
      period = 360 / freq;
      bs = days360(prev, settle, euro);
      nc = days360(settle, nxt, euro);
    }
    if (kind === "COUPDAYS") return period;
    if (kind === "COUPDAYBS") return bs;
    if (kind === "COUPDAYSNC") return nc;
    return VALUE;
  }
  function holidaySerials(values) {
    const out = new Set();
    for (const v of values) {
      if (v === null || v === undefined) continue;
      if (!isNum(v)) return null;
      out.add(Math.trunc(v));
    }
    return out;
  }
  const DEFAULT_WEEKEND = new Set([5, 6]); // Sat/Sun, Mon=0 numbering
  const WEEKEND_CODES = { 1: [5, 6], 2: [6, 0], 3: [0, 1], 4: [1, 2], 5: [2, 3], 6: [3, 4], 7: [4, 5], 11: [6], 12: [0], 13: [1], 14: [2], 15: [3], 16: [4], 17: [5] };
  function weekendSet(spec) {
    if (isNum(spec)) { const c = WEEKEND_CODES[Math.trunc(spec)]; return c ? new Set(c) : null; }
    if (typeof spec === "string") {
      if (spec.length !== 7 || /[^01]/.test(spec)) return null;
      const out = new Set(); for (let i = 0; i < 7; i++) if (spec[i] === "1") out.add(i);
      return out.size < 7 ? out : null;
    }
    return null;
  }
  function isWorkday(d, holidays, weekend) {
    const mon0 = (d.getUTCDay() + 6) % 7;
    return !(weekend || DEFAULT_WEEKEND).has(mon0) && !holidays.has(dateToSerial(d));
  }
  function networkdays(a, b, holidays, weekend) {
    if (b < a) return -networkdays(b, a, holidays, weekend);
    let count = 0;
    for (let t = a.getTime(); t <= b.getTime(); t += DAY_MS) {
      if (isWorkday(new Date(t), holidays, weekend)) count++;
    }
    return count;
  }
  function workday(start, days, holidays, weekend) {
    const step = days >= 0 ? 1 : -1;
    let remaining = Math.abs(days), t = start.getTime();
    while (remaining) {
      t += step * DAY_MS;
      if (isWorkday(new Date(t), holidays, weekend)) remaining--;
    }
    return new Date(t);
  }
  function textFormat(value, fmt) {
    if (typeof fmt !== "string" || fmt === "") return VALUE;
    if (!isNum(value)) { const t = toText(value); return isErr(t) ? t : t; }
    const low = fmt.toLowerCase();
    if (low.includes("y") || (low.includes("d") && low.includes("m"))) {
      const day = new Date(Date.UTC(1899, 11, 30) + Math.floor(value) * 86400000 + Math.round((value - Math.floor(value)) * 86400000));
      if (Number.isNaN(day.getTime())) return VALUE;
      let out = "", i = 0;
      while (i < fmt.length) {
        const rest = low.slice(i);
        if (rest.startsWith("yyyy")) { out += String(day.getUTCFullYear()).padStart(4, "0"); i += 4; }
        else if (rest.startsWith("yy")) { out += String(day.getUTCFullYear() % 100).padStart(2, "0"); i += 2; }
        else if (rest.startsWith("mmmm")) { out += MONTHS_FULL[day.getUTCMonth()]; i += 4; }
        else if (rest.startsWith("mmm")) { out += MONTHS_ABBR[day.getUTCMonth()]; i += 3; }
        else if (rest.startsWith("mm")) { out += String(day.getUTCMonth() + 1).padStart(2, "0"); i += 2; }
        else if (rest.startsWith("dd")) { out += String(day.getUTCDate()).padStart(2, "0"); i += 2; }
        else if (rest.startsWith("m")) { out += String(day.getUTCMonth() + 1); i += 1; }
        else if (rest.startsWith("d")) { out += String(day.getUTCDate()); i += 1; }
        else { out += fmt[i]; i += 1; }
      }
      return out;
    }
    let prefix = "", body = fmt;
    if (body.startsWith("$")) { prefix = "$"; body = body.slice(1); }
    const pct = body.endsWith("%"); if (pct) body = body.slice(0, -1);
    if (!/^[#0,]+(?:\.[#0]+)?$/.test(body)) return VALUE;
    const grouping = body.includes(",");
    const dot = body.indexOf(".");
    const intpat = dot < 0 ? body : body.slice(0, dot);
    const decpat = dot < 0 ? "" : body.slice(dot + 1);
    if (!intpat.includes("0")) return VALUE;
    const decimals = decpat.length, minDec = (decpat.match(/0/g) || []).length;
    let scaled = roundHalfAway(value * (pct ? 100 : 1), decimals);
    const neg = scaled < 0; scaled = Math.abs(scaled);
    let intPart = Math.floor(scaled);
    const frac = scaled - intPart;
    let fracDigits = Math.round(frac * Math.pow(10, decimals));
    if (fracDigits >= Math.pow(10, decimals)) { intPart += 1; fracDigits = 0; }
    let intStr = grouping ? String(intPart).replace(/\B(?=(\d{3})+(?!\d))/g, ",") : String(intPart);
    let out = (neg ? "-" : "") + prefix + intStr;
    if (decimals) {
      let dstr = String(fracDigits).padStart(decimals, "0");
      while (dstr.length > minDec && dstr.endsWith("0")) dstr = dstr.slice(0, -1);
      if (dstr) out += "." + dstr;
    }
    return out + (pct ? "%" : "");
  }

  function colToNum(col) { let n = 0; for (const ch of col) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
  function numToCol(n) { let out = ""; while (n) { const r = (n - 1) % 26; n = Math.floor((n - 1) / 26); out = String.fromCharCode(65 + r) + out; } return out; }
  function splitRef(ref) { const m = /^([A-Z]+)(\d+)$/.exec(ref); return [colToNum(m[1]), parseInt(m[2], 10)]; }
  function iterRange(a, b) {
    const [c1, r1] = splitRef(a), [c2, r2] = splitRef(b); const out = [];
    for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) out.push(numToCol(c) + r);
    return out;
  }

  function criteriaMatch(value, criteria) {
    if (isErr(criteria)) return false;
    if (typeof criteria === "string") {
      const m = /^(>=|<=|<>|>|<|=)?(.*)$/.exec(criteria);
      const op = m[1] || "=", rest = m[2];
      const numCrit = rest !== "" && !Number.isNaN(Number(rest)) ? Number(rest) : null;
      if (numCrit !== null && isNum(value)) {
        return { "=": value === numCrit, "<>": value !== numCrit, ">": value > numCrit, "<": value < numCrit, ">=": value >= numCrit, "<=": value <= numCrit }[op];
      }
      const a = value === null || value === undefined ? "" : String(value).toLowerCase();
      const b = rest.toLowerCase();
      return { "=": a === b, "<>": a !== b, ">": a > b, "<": a < b, ">=": a >= b, "<=": a <= b }[op];
    }
    if (isNum(criteria)) return isNum(value) && value === criteria;
    if (typeof criteria === "boolean") return value === criteria;
    return false;
  }

  function flatten(args) { const out = []; for (const a of args) { if (Array.isArray(a)) out.push(...a); else out.push(a); } return out; }

  function rangeWidth(node) {
    if (node[0] === "range") { const [c1] = splitRef(node[2]), [c2] = splitRef(node[3]); return Math.abs(c2 - c1) + 1; }
    if (node[0] === "ref") return 1;
    return null;
  }
  function lookupCmp(value, target) {
    let a, b;
    if (isNum(value) && isNum(target)) { a = value; b = target; }
    else if (typeof value === "string" && typeof target === "string") { a = value.toLowerCase(); b = target.toLowerCase(); }
    else return null;
    return a > b ? 1 : a < b ? -1 : 0;
  }

  function evaluate(node, resolve, resolveRange) {
    const kind = node[0];
    if (kind === "num" || kind === "str" || kind === "bool") return node[1];
    if (kind === "name") return NAME;
    if (kind === "ref") return resolve(node[1], node[2]);
    if (kind === "range") return resolveRange(node[1], node[2], node[3]);
    if (kind === "percent") { const v = toNum(evaluate(node[1], resolve, resolveRange)); return isErr(v) ? v : v / 100; }
    if (kind === "unary") { const v = toNum(evaluate(node[2], resolve, resolveRange)); if (isErr(v)) return v; return node[1] === "-" ? -v : v; }
    if (kind === "binop") return evalBinop(node[1], node[2], node[3], resolve, resolveRange);
    if (kind === "call") return evalCall(node[1], node[2], resolve, resolveRange);
    return VALUE;
  }

  function evalBinop(op, ln, rn, resolve, resolveRange) {
    const left = evaluate(ln, resolve, resolveRange), right = evaluate(rn, resolve, resolveRange);
    if (isErr(left)) return left; if (isErr(right)) return right;
    if (op === "&") { const a = toText(left), b = toText(right); return isErr(a) ? a : isErr(b) ? b : a + b; }
    if (["+", "-", "*", "/", "^"].includes(op)) {
      const a = toNum(left), b = toNum(right);
      if (isErr(a)) return a; if (isErr(b)) return b;
      if (op === "+") return a + b; if (op === "-") return a - b; if (op === "*") return a * b;
      if (op === "/") return b === 0 ? DIV0 : a / b;
      const p = Math.pow(a, b); return Number.isNaN(p) ? NUM : p;
    }
    // comparisons
    let a, b;
    if (isNum(left) && isNum(right)) { a = left; b = right; }
    else if (typeof left === "string" && typeof right === "string") { a = left.toLowerCase(); b = right.toLowerCase(); }
    else if (typeof left === "boolean" && typeof right === "boolean") { a = left; b = right; }
    else if ((left === null || left === undefined) && isNum(right)) { a = 0; b = right; }
    else if ((right === null || right === undefined) && isNum(left)) { a = left; b = 0; }
    else return VALUE;
    return { "=": a === b, "<>": a !== b, "<": a < b, "<=": a <= b, ">": a > b, ">=": a >= b }[op];
  }

  function textBeforeAfter(isBefore, args) {
    if (args.length < 2 || args.length > 6) return VALUE;
    const t = toText(args[0]); if (isErr(t)) return t;
    const d = toText(args[1]); if (isErr(d)) return d;
    let inst = 1, matchMode = 0, matchEnd = 0;
    if (args.length >= 3) { const n = toNum(args[2]); if (isErr(n)) return n; inst = Math.trunc(n); }
    if (args.length >= 4) { const n = toNum(args[3]); if (isErr(n)) return n; matchMode = Math.trunc(n); }
    if (args.length >= 5) { const n = toNum(args[4]); if (isErr(n)) return n; matchEnd = Math.trunc(n); }
    if (inst === 0) return VALUE;
    if (d === "") return isBefore ? (inst > 0 ? "" : t) : (inst > 0 ? t : "");
    const hay = matchMode === 1 ? t.toLowerCase() : t;
    const needle = matchMode === 1 ? d.toLowerCase() : d;
    const occ = []; let pos = 0;
    while (true) { const i = hay.indexOf(needle, pos); if (i < 0) break; occ.push(i); pos = i + Math.max(1, needle.length); }
    let idx = null;
    if (inst > 0 && inst <= occ.length) idx = occ[inst - 1];
    if (inst < 0 && occ.length + inst >= 0) idx = occ[occ.length + inst];
    if (idx === null) {
      if (matchEnd === 1) return isBefore ? t : "";
      return args.length >= 6 ? args[5] : NA;
    }
    return isBefore ? t.slice(0, idx) : t.slice(idx + d.length);
  }

  function evalCall(name, argNodes, resolve, resolveRange) {
    const ev = (n) => evaluate(n, resolve, resolveRange);
    if (name === "IF") {
      if (![2, 3].includes(argNodes.length)) return VALUE;
      const cond = ev(argNodes[0]); if (isErr(cond)) return cond;
      const truthy = typeof cond === "boolean" ? cond : (isNum(toNum(cond)) ? toNum(cond) !== 0 : false);
      return truthy ? ev(argNodes[1]) : (argNodes.length === 3 ? ev(argNodes[2]) : false);
    }
    if (name === "IFERROR") { if (argNodes.length !== 2) return VALUE; const v = ev(argNodes[0]); return isErr(v) ? ev(argNodes[1]) : v; }
    if (["SUMIF", "COUNTIF", "AVERAGEIF"].includes(name)) {
      if (![2, 3].includes(argNodes.length)) return VALUE;
      const critRange = ev(argNodes[0]), criteria = ev(argNodes[1]);
      if (isErr(criteria)) return criteria;
      const critVals = Array.isArray(critRange) ? critRange : [critRange];
      for (const v of critVals) if (isErr(v)) return v;
      if (name === "COUNTIF") { if (argNodes.length !== 2) return VALUE; return critVals.filter((v) => criteriaMatch(v, criteria)).length; }
      const sumRange = argNodes.length === 3 ? ev(argNodes[2]) : critRange;
      if (isErr(sumRange)) return sumRange;
      const sumVals = Array.isArray(sumRange) ? sumRange : [sumRange];
      for (const v of sumVals) if (isErr(v)) return v;
      const matched = [];
      critVals.forEach((cv, idx) => { const sv = sumVals[idx]; if (criteriaMatch(cv, criteria) && isNum(sv)) matched.push(sv); });
      if (name === "SUMIF") return matched.reduce((s, x) => s + x, 0);
      return matched.length ? matched.reduce((s, x) => s + x, 0) / matched.length : DIV0;
    }
    if (name === "IFNA") { if (argNodes.length !== 2) return VALUE; const v = ev(argNodes[0]); return (isErr(v) && v.__excelError === "#N/A") ? ev(argNodes[1]) : v; }
    if (name === "IFS") {
      if (argNodes.length < 2 || argNodes.length % 2) return VALUE;
      for (let i = 0; i < argNodes.length; i += 2) {
        const cond = ev(argNodes[i]); if (isErr(cond)) return cond;
        const truthy = typeof cond === "boolean" ? cond : (isNum(toNum(cond)) ? toNum(cond) !== 0 : false);
        if (truthy) return ev(argNodes[i + 1]);
      }
      return NA;
    }
    if (name === "SWITCH") {
      if (argNodes.length < 3) return VALUE;
      const expr = ev(argNodes[0]); if (isErr(expr)) return expr;
      const pairs = argNodes.length - 1;
      const hasDefault = pairs % 2 === 1;
      const pairCount = hasDefault ? pairs - 1 : pairs;
      for (let i = 1; i < 1 + pairCount; i += 2) {
        const mv = ev(argNodes[i]); if (isErr(mv)) return mv;
        if (criteriaMatch(mv, expr)) return ev(argNodes[i + 1]);
      }
      if (hasDefault) return ev(argNodes[argNodes.length - 1]);
      return NA;
    }
    if (["SUMIFS", "COUNTIFS", "AVERAGEIFS", "MAXIFS", "MINIFS"].includes(name)) {
      const lead = name === "COUNTIFS" ? 0 : 1;
      if (argNodes.length < lead + 2 || (argNodes.length - lead) % 2) return VALUE;
      const ranges = [], criteria = [];
      for (let i = lead; i < argNodes.length; i += 2) {
        const rv = ev(argNodes[i]); if (isErr(rv)) return rv;
        ranges.push(Array.isArray(rv) ? rv : [rv]);
        const cv = ev(argNodes[i + 1]); if (isErr(cv)) return cv;
        criteria.push(cv);
      }
      if (new Set(ranges.map((r) => r.length)).size !== 1) return VALUE;
      for (const r of ranges) for (const v of r) if (isErr(v)) return v;
      const keep = [];
      for (let i = 0; i < ranges[0].length; i++) if (ranges.every((r, k) => criteriaMatch(r[i], criteria[k]))) keep.push(i);
      if (name === "COUNTIFS") return keep.length;
      const vals = ev(argNodes[0]); if (isErr(vals)) return vals;
      const sumVals = Array.isArray(vals) ? vals : [vals];
      if (sumVals.length !== ranges[0].length) return VALUE;
      const matched = keep.map((i) => sumVals[i]).filter(isNum);
      if (name === "SUMIFS") return matched.reduce((s, x) => s + x, 0);
      if (name === "MAXIFS") return matched.length ? Math.max(...matched) : 0;
      if (name === "MINIFS") return matched.length ? Math.min(...matched) : 0;
      return matched.length ? matched.reduce((s, x) => s + x, 0) / matched.length : DIV0;
    }
    if (name === "XLOOKUP") {
      if (![3, 4, 5, 6].includes(argNodes.length)) return VALUE;
      const lookup = ev(argNodes[0]); if (isErr(lookup)) return lookup;
      const la = ev(argNodes[1]); if (isErr(la)) return la;
      const ra = ev(argNodes[2]); if (isErr(ra)) return ra;
      const keys = Array.isArray(la) ? la : [la];
      const rets = Array.isArray(ra) ? ra : [ra];
      if (!keys.length || rets.length % keys.length) return VALUE;
      const per = rets.length / keys.length;
      let matchMode = 0;
      if (argNodes.length >= 5) { const mm = ev(argNodes[4]); if (isErr(mm)) return mm; if (!isNum(mm)) return VALUE; matchMode = mm; }
      let searchMode = 1;
      if (argNodes.length >= 6) { const sm = ev(argNodes[5]); if (isErr(sm)) return sm; if (!isNum(sm)) return VALUE; searchMode = sm; }
      const order = keys.map((_, i) => i); if (searchMode < 0) order.reverse();
      let found = null;
      for (const i of order) if (criteriaMatch(keys[i], lookup)) { found = i; break; }
      if (found === null && (matchMode === -1 || matchMode === 1)) {
        for (const i of order) {
          const cmp = lookupCmp(keys[i], lookup); if (cmp === null || cmp === 0) continue;
          if (matchMode === -1 && cmp < 0 && (found === null || lookupCmp(keys[i], keys[found]) === 1)) found = i;
          if (matchMode === 1 && cmp > 0 && (found === null || lookupCmp(keys[i], keys[found]) === -1)) found = i;
        }
      }
      if (found === null) return argNodes.length >= 4 ? ev(argNodes[3]) : NA;
      const row = rets.slice(found * per, (found + 1) * per);
      return per === 1 ? row[0] : row;
    }
    if (name === "VLOOKUP") {
      if (![3, 4].includes(argNodes.length)) return VALUE;
      const lookup = ev(argNodes[0]); if (isErr(lookup)) return lookup;
      const table = ev(argNodes[1]); if (isErr(table)) return table;
      const width = rangeWidth(argNodes[1]); if (width === null) return VALUE;
      const cells = Array.isArray(table) ? table : [table];
      const rows = []; for (let i = 0; i < cells.length; i += width) rows.push(cells.slice(i, i + width));
      const col = ev(argNodes[2]); if (!isNum(col)) return VALUE;
      const idx = Math.trunc(col);
      if (idx < 1 || idx > width) return REF;
      let exact = false;
      if (argNodes.length === 4) { const flag = ev(argNodes[3]); if (isErr(flag)) return flag; exact = flag === false || (isNum(flag) && flag === 0); }
      if (exact) { for (const row of rows) if (criteriaMatch(row[0], lookup)) return row[idx - 1]; return NA; }
      let found = null;
      for (const row of rows) { const cmp = lookupCmp(row[0], lookup); if (cmp !== null && cmp <= 0) found = row; }
      return found !== null ? found[idx - 1] : NA;
    }
    if (name === "CHOOSE") {
      // Only the chosen argument is evaluated (Excel semantics).
      if (argNodes.length < 2) return VALUE;
      const idxV = ev(argNodes[0]); if (isErr(idxV)) return idxV;
      if (!isNum(idxV)) return VALUE;
      const idx = Math.trunc(idxV);
      if (idx < 1 || idx > argNodes.length - 1) return VALUE;
      return ev(argNodes[idx]);
    }
    if (name === "OFFSET") {
      if (![3, 4, 5].includes(argNodes.length)) return VALUE;
      const base = argNodes[0];
      let c1, r1, baseW, baseH;
      if (base[0] === "ref") { [c1, r1] = splitRef(base[2]); baseW = 1; baseH = 1; }
      else if (base[0] === "range") { const [a1, b1] = splitRef(base[2]), [a2, b2] = splitRef(base[3]); c1 = a1; r1 = b1; baseW = Math.abs(a2 - a1) + 1; baseH = Math.abs(b2 - b1) + 1; }
      else return VALUE;
      const nums = [];
      for (const node of argNodes.slice(1)) { const v = ev(node); if (isErr(v)) return v; if (!isNum(v)) return VALUE; nums.push(v); }
      const newC = c1 + Math.trunc(nums[1]), newR = r1 + Math.trunc(nums[0]);
      if (newC < 1 || newR < 1) return REF;
      const height = nums.length >= 3 ? Math.trunc(nums[2]) : baseH;
      const width = nums.length >= 4 ? Math.trunc(nums[3]) : baseW;
      if (height < 1 || width < 1) return REF;
      const start = numToCol(newC) + newR;
      if (height === 1 && width === 1) return resolve(base[1], start);
      return resolveRange(base[1], start, numToCol(newC + width - 1) + (newR + height - 1));
    }
    if (["ROW", "COLUMN", "ROWS", "COLUMNS"].includes(name)) {
      // Reference-shape functions read the AST node, not the value.
      // No argument is #VALUE! (no containing-cell context), as in Python.
      if (argNodes.length !== 1) return VALUE;
      const node = argNodes[0];
      if (node[0] === "ref") {
        const [c, r] = splitRef(node[2]);
        if (name === "ROW") return r;
        if (name === "COLUMN") return c;
        return 1;
      }
      if (node[0] === "range") {
        const [c1, r1] = splitRef(node[2]), [c2, r2] = splitRef(node[3]);
        const rows = Math.abs(r2 - r1) + 1, cols = Math.abs(c2 - c1) + 1;
        if (name === "ROWS") return rows;
        if (name === "COLUMNS") return cols;
        if (name === "ROW") { const lo = Math.min(r1, r2); return Array.from({ length: rows }, (_, i) => lo + i); }
        const lo = Math.min(c1, c2); return Array.from({ length: cols }, (_, i) => lo + i);
      }
      return VALUE;
    }
    if (name === "INDEX") {
      if (![2, 3].includes(argNodes.length)) return VALUE;
      const width = rangeWidth(argNodes[0]); if (width === null) return VALUE;
      const arr = ev(argNodes[0]); if (isErr(arr)) return arr;
      const cells = Array.isArray(arr) ? arr : [arr];
      const rows = []; for (let i = 0; i < cells.length; i += width) rows.push(cells.slice(i, i + width));
      const rn = ev(argNodes[1]); if (!isNum(rn)) return VALUE;
      const r = Math.trunc(rn);
      if (argNodes.length === 2 && (width === 1 || rows.length === 1)) return r >= 1 && r <= cells.length ? cells[r - 1] : REF;
      if (r < 1 || r > rows.length) return REF;
      if (argNodes.length === 2) return rows[r - 1];
      const cn = ev(argNodes[2]); if (!isNum(cn)) return VALUE;
      const c = Math.trunc(cn);
      return c >= 1 && c <= width ? rows[r - 1][c - 1] : REF;
    }
    if (name === "MATCH") {
      if (![2, 3].includes(argNodes.length)) return VALUE;
      const lookup = ev(argNodes[0]); if (isErr(lookup)) return lookup;
      const arr = ev(argNodes[1]); if (isErr(arr)) return arr;
      const vals = Array.isArray(arr) ? arr : [arr];
      let mtype = 1;
      if (argNodes.length === 3) { const t = ev(argNodes[2]); if (isErr(t)) return t; if (!isNum(t)) return VALUE; mtype = t; }
      if (mtype === 0) { for (let i = 0; i < vals.length; i++) if (criteriaMatch(vals[i], lookup)) return i + 1; return NA; }
      let best = null;
      for (let i = 0; i < vals.length; i++) { const cmp = lookupCmp(vals[i], lookup); if (cmp === null) continue; if (mtype > 0 && cmp <= 0) best = i; if (mtype < 0 && cmp >= 0) best = i; }
      return best !== null ? best + 1 : NA;
    }
    if (name === "SUMPRODUCT") {
      const arrays = [];
      for (const a of argNodes) { const v = ev(a); const vals = Array.isArray(v) ? v : [v]; for (const it of vals) if (isErr(it)) return it; arrays.push(vals.map((x) => (isNum(x) ? x : 0))); }
      if (!arrays.length || new Set(arrays.map((a) => a.length)).size !== 1) return VALUE;
      let total = 0; for (let r = 0; r < arrays[0].length; r++) { let p = 1; for (const a of arrays) p *= a[r]; total += p; }
      return total;
    }
    if (["AND", "OR", "NOT"].includes(name)) {
      const vals = argNodes.map(ev); const flat = flatten(vals);
      for (const v of flat) if (isErr(v)) return v;
      const bools = flat.filter((v) => v !== null && v !== undefined).map((v) => typeof v === "boolean" ? v : isNum(v) ? v !== 0 : null);
      if (bools.some((b) => b === null)) return VALUE;
      if (name === "AND") return bools.every(Boolean);
      if (name === "OR") return bools.some(Boolean);
      return bools.length === 1 ? !bools[0] : VALUE;
    }
    const args = argNodes.map(ev); const flat = flatten(args);
    for (const v of flat) if (isErr(v)) return v;
    const nums = flat.filter(isNum);
    switch (name) {
      case "SUM": return nums.reduce((s, x) => s + x, 0);
      case "AVERAGE": return nums.length ? nums.reduce((s, x) => s + x, 0) / nums.length : DIV0;
      case "MIN": return nums.length ? Math.min(...nums) : 0;
      case "MAX": return nums.length ? Math.max(...nums) : 0;
      case "COUNT": return nums.length;
      case "COUNTA": return flat.filter((v) => v !== null && v !== undefined && v !== "").length;
      case "COUNTBLANK": return flat.filter((v) => v === null || v === undefined || v === "").length;
      case "LARGE": case "SMALL": {
        if (args.length !== 2 || !isNum(args[1])) return VALUE;
        const vals = flatten([args[0]]).filter(isNum);
        const k = Math.trunc(args[1]);
        if (k < 1 || k > vals.length) return NUM;
        vals.sort((a, b) => name === "LARGE" ? b - a : a - b);
        return vals[k - 1];
      }
      case "MEDIAN": {
        if (!nums.length) return NUM;
        const s = [...nums].sort((a, b) => a - b);
        const n = s.length;
        return n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2;
      }
      case "PERCENTILE.INC": case "PERCENTILE": case "PERCENTILE.EXC":
      case "QUARTILE.INC": case "QUARTILE": case "QUARTILE.EXC": {
        if (args.length !== 2 || !isNum(args[1])) return VALUE;
        const vals = flatten([args[0]]).filter(isNum).sort((a, b) => a - b);
        if (!vals.length) return NUM;
        const exc = name.endsWith(".EXC");
        let k;
        if (name.startsWith("QUARTILE")) {
          const quart = Math.trunc(args[1]);
          if (quart < (exc ? 1 : 0) || quart > (exc ? 3 : 4)) return NUM;
          k = quart / 4;
        } else k = args[1];
        const n = vals.length;
        let rank;
        if (exc) {
          if (k <= 0 || k >= 1) return NUM;
          rank = k * (n + 1);
          if (rank < 1 || rank > n) return NUM;
        } else {
          if (k < 0 || k > 1) return NUM;
          rank = k * (n - 1) + 1;
        }
        const lo = Math.floor(rank), hi = Math.ceil(rank);
        return lo === hi ? vals[lo - 1] : vals[lo - 1] + (rank - lo) * (vals[hi - 1] - vals[lo - 1]);
      }
      case "RANK.EQ": case "RANK": case "RANK.AVG": {
        if (![2, 3].includes(args.length) || !isNum(args[0])) return VALUE;
        if (args.length === 3 && !isNum(args[2])) return VALUE;
        const target = args[0];
        const vals = flatten([args[1]]).filter(isNum);
        if (!vals.includes(target)) return NA;
        const ascending = args.length === 3 && args[2] !== 0;
        const better = vals.filter((v) => ascending ? v < target : v > target).length;
        const ties = vals.filter((v) => v === target).length;
        return name === "RANK.AVG" ? better + (ties + 1) / 2 : better + 1;
      }
      case "DATE": {
        if (args.length !== 3 || !args.every(isNum)) return VALUE;
        let [y, m, d] = args.map(Math.trunc);
        if (y >= 0 && y < 1900) y += 1900;
        if (y < 0) return NUM;
        const total = y * 12 + (m - 1);
        const yy = Math.floor(total / 12), mm = total - yy * 12;
        const base = new Date(Date.UTC(yy, mm, 1) + (d - 1) * DAY_MS);
        const serial = dateToSerial(base);
        return serial >= 0 ? serial : NUM;
      }
      case "YEAR": case "MONTH": case "DAY": {
        if (args.length !== 1) return VALUE;
        const dt = serialToDate(args[0]);
        if (isErr(dt)) return dt;
        return name === "YEAR" ? dt.getUTCFullYear()
          : name === "MONTH" ? dt.getUTCMonth() + 1 : dt.getUTCDate();
      }
      case "EDATE": case "EOMONTH": {
        if (args.length !== 2 || !isNum(args[1])) return VALUE;
        const dt = serialToDate(args[0]);
        if (isErr(dt)) return dt;
        const months = Math.trunc(args[1]);
        let out;
        if (name === "EDATE") out = shiftMonths(dt, months);
        else {
          const first = new Date(Date.UTC(dt.getUTCFullYear(), dt.getUTCMonth(), 1));
          out = new Date(shiftMonths(first, months + 1).getTime() - DAY_MS);
        }
        const serial = dateToSerial(out);
        return serial >= 0 ? serial : NUM;
      }
      case "WEEKDAY": {
        if (args.length < 1 || args.length > 2) return VALUE;
        const dt = serialToDate(args[0]);
        if (isErr(dt)) return dt;
        let rtype = 1;
        if (args.length === 2) {
          if (!isNum(args[1])) return VALUE;
          rtype = Math.trunc(args[1]);
        }
        const mon0 = (dt.getUTCDay() + 6) % 7;
        if (rtype === 1) return (mon0 + 1) % 7 + 1;
        if (rtype === 2) return mon0 + 1;
        if (rtype === 3) return mon0;
        return VALUE;
      }
      case "WEEKNUM": case "ISOWEEKNUM": {
        if (name === "WEEKNUM" && ![1, 2].includes(args.length)) return VALUE;
        if (name === "ISOWEEKNUM" && args.length !== 1) return VALUE;
        const dt = serialToDate(args[0]);
        if (isErr(dt)) return dt;
        if (name === "ISOWEEKNUM") return isoWeek(dt);
        let rtype = 1;
        if (args.length === 2) {
          if (!isNum(args[1])) return VALUE;
          rtype = Math.trunc(args[1]);
        }
        return weeknum(dt, rtype);
      }
      case "DAYS": {
        if (args.length !== 2) return VALUE;
        const a = serialToDate(args[0]), b = serialToDate(args[1]);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        return Math.round((a - b) / DAY_MS);
      }
      case "DATEDIF": {
        if (args.length !== 3 || typeof args[2] !== "string") return VALUE;
        const a = serialToDate(args[0]), b = serialToDate(args[1]);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        return datedif(a, b, args[2]);
      }
      case "DAYS360": {
        if (![2, 3].includes(args.length)) return VALUE;
        const a = serialToDate(args[0]), b = serialToDate(args[1]);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        let european = false;
        if (args.length === 3) {
          if (typeof args[2] === "boolean") european = args[2];
          else if (isNum(args[2])) european = args[2] !== 0;
          else return VALUE;
        }
        return days360(a, b, european);
      }
      case "YEARFRAC": {
        if (![2, 3].includes(args.length)) return VALUE;
        const a = serialToDate(args[0]), b = serialToDate(args[1]);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        let basis = 0;
        if (args.length === 3) {
          if (!isNum(args[2])) return VALUE;
          basis = Math.trunc(args[2]);
        }
        if (basis < 0 || basis > 4) return NUM;
        return yearfrac(a, b, basis);
      }
      case "COUPNUM": case "COUPDAYS": case "COUPDAYBS": case "COUPDAYSNC": case "COUPNCD": case "COUPPCD": {
        if (![3, 4].includes(args.length)) return VALUE;
        const settle = serialToDate(args[0]), maturity = serialToDate(args[1]);
        if (isErr(settle)) return settle;
        if (isErr(maturity)) return maturity;
        if (!isNum(args[2])) return VALUE;
        let basis = 0;
        if (args.length === 4) { if (!isNum(args[3])) return VALUE; basis = Math.trunc(args[3]); }
        return coup(settle, maturity, Math.trunc(args[2]), basis, name);
      }
      case "TIME": {
        if (args.length !== 3 || !args.every(isNum)) return VALUE;
        const [h, m, s] = args.map(Math.trunc);
        const total = h * 3600 + m * 60 + s;
        if (total < 0) return NUM;
        return (total % 86400) / 86400;
      }
      case "HOUR": case "MINUTE": case "SECOND": {
        if (args.length !== 1 || !isNum(args[0])) return VALUE;
        if (args[0] < 0) return NUM;
        const secs = Math.round((args[0] - Math.floor(args[0])) * 86400) % 86400;
        if (name === "HOUR") return Math.floor(secs / 3600);
        if (name === "MINUTE") return Math.floor((secs % 3600) / 60);
        return secs % 60;
      }
      case "NETWORKDAYS": case "WORKDAY": {
        if (name === "NETWORKDAYS" && ![2, 3].includes(args.length)) return VALUE;
        if (name === "WORKDAY" && (![2, 3].includes(args.length) || !isNum(args[1]))) return VALUE;
        const start = serialToDate(args[0]);
        if (isErr(start)) return start;
        let holidays = new Set();
        if (args.length === 3) {
          const hs = holidaySerials(flatten([args[2]]));
          if (hs === null) return VALUE;
          holidays = hs;
        }
        if (name === "NETWORKDAYS") {
          const end = serialToDate(args[1]);
          if (isErr(end)) return end;
          return networkdays(start, end, holidays);
        }
        const out = workday(start, Math.trunc(args[1]), holidays);
        const serial = dateToSerial(out);
        return serial >= 0 ? serial : NUM;
      }
      case "NETWORKDAYS.INTL": case "WORKDAY.INTL": {
        const isNet = name.startsWith("NETWORKDAYS");
        if (![2, 3, 4].includes(args.length)) return VALUE;
        if (!isNet && !isNum(args[1])) return VALUE;
        const start = serialToDate(args[0]);
        if (isErr(start)) return start;
        let weekend = DEFAULT_WEEKEND, holIdx = 2;
        if (args.length >= 3) {
          const ws = weekendSet(args[2]);
          if (ws === null) return VALUE;
          weekend = ws; holIdx = 3;
        }
        let holidays = new Set();
        if (args.length > holIdx) {
          const hs = holidaySerials(flatten([args[holIdx]]));
          if (hs === null) return VALUE;
          holidays = hs;
        }
        if (isNet) {
          const end = serialToDate(args[1]);
          if (isErr(end)) return end;
          return networkdays(start, end, holidays, weekend);
        }
        const out = workday(start, Math.trunc(args[1]), holidays, weekend);
        const serial = dateToSerial(out);
        return serial >= 0 ? serial : NUM;
      }
      case "VALUE": {
        if (args.length !== 1) return VALUE;
        return valueFromText(args[0]);
      }
      case "DATEVALUE": {
        if (args.length !== 1) return VALUE;
        return datevalueFromText(args[0]);
      }
      case "TIMEVALUE": {
        if (args.length !== 1) return VALUE;
        return timevalueFromText(args[0]);
      }
      case "TEXT": {
        if (args.length !== 2) return VALUE;
        return textFormat(args[0], args[1]);
      }
      case "TEXTJOIN": {
        if (args.length < 3) return VALUE;
        const delim = toText(args[0]); if (isErr(delim)) return delim;
        const ignore = typeof args[1] === "boolean" ? args[1] : isNum(args[1]) ? args[1] !== 0 : null;
        if (ignore === null) return VALUE;
        let texts = flatten(args.slice(2)).map((v) => toText(v));
        if (texts.some(isErr)) return VALUE;
        texts = texts.map(String);
        if (ignore) texts = texts.filter((t) => t !== "");
        return texts.join(delim);
      }
      case "ROUND": case "ROUNDUP": case "ROUNDDOWN": {
        if (args.length !== 2) return VALUE;
        const x = toNum(args[0]), d = toNum(args[1]); if (isErr(x) || isErr(d)) return isErr(x) ? x : d;
        const f = Math.pow(10, d);
        if (name === "ROUND") return Math.sign(x) * Math.round(Math.abs(x) * f) / f;
        if (name === "ROUNDUP") return Math.sign(x) * Math.ceil(Math.abs(x) * f) / f;
        return Math.sign(x) * Math.floor(Math.abs(x) * f) / f;
      }
      case "INT": { const x = toNum(args[0]); return isErr(x) ? x : Math.floor(x); }
      case "MOD": { const a = toNum(args[0]), b = toNum(args[1]); if (isErr(a) || isErr(b)) return VALUE; return b === 0 ? DIV0 : a - b * Math.floor(a / b); }
      case "ABS": { const x = toNum(args[0]); return isErr(x) ? x : Math.abs(x); }
      case "SQRT": { const x = toNum(args[0]); return isErr(x) ? x : x < 0 ? NUM : Math.sqrt(x); }
      case "POWER": { const a = toNum(args[0]), b = toNum(args[1]); if (isErr(a) || isErr(b)) return VALUE; const p = Math.pow(a, b); return Number.isNaN(p) ? NUM : p; }
      case "LEN": { const t = toText(args[0]); return isErr(t) ? t : t.length; }
      case "LEFT": case "RIGHT": {
        const t = toText(args[0]); if (isErr(t)) return t;
        const n = args.length > 1 ? toNum(args[1]) : 1; if (isErr(n)) return n;
        return name === "LEFT" ? t.slice(0, n) : t.slice(Math.max(0, t.length - n));
      }
      case "MID": { const t = toText(args[0]); if (isErr(t)) return t; const s = toNum(args[1]), n = toNum(args[2]); if (isErr(s) || isErr(n)) return VALUE; return t.slice(Math.max(0, s - 1), Math.max(0, s - 1) + n); }
      case "TEXTBEFORE": return textBeforeAfter(true, args);
      case "TEXTAFTER": return textBeforeAfter(false, args);
      case "SUBSTITUTE": {
        if (args.length < 3 || args.length > 4) return VALUE;
        const t = toText(args[0]); if (isErr(t)) return t;
        const o = toText(args[1]); if (isErr(o)) return o;
        const nw = toText(args[2]); if (isErr(nw)) return nw;
        if (o === "") return t;
        if (args.length === 4) {
          const n = toNum(args[3]); if (isErr(n)) return n;
          const inst = Math.trunc(n); if (inst < 1) return VALUE;
          let pos = 0, count = 0, idx = -1;
          while (true) { const i = t.indexOf(o, pos); if (i < 0) break; count++; if (count === inst) { idx = i; break; } pos = i + o.length; }
          return idx < 0 ? t : t.slice(0, idx) + nw + t.slice(idx + o.length);
        }
        return t.split(o).join(nw);
      }
      case "REPLACE": {
        if (args.length !== 4) return VALUE;
        const t = toText(args[0]); if (isErr(t)) return t;
        const s = toNum(args[1]), n = toNum(args[2]); if (isErr(s) || isErr(n)) return VALUE;
        const start = Math.trunc(s), cnt = Math.trunc(n);
        if (start < 1 || cnt < 0) return VALUE;
        const nw = toText(args[3]); if (isErr(nw)) return nw;
        return t.slice(0, start - 1) + nw + t.slice(start - 1 + cnt);
      }
      case "FIND": case "SEARCH": {
        if (args.length < 2 || args.length > 3) return VALUE;
        const nd = toText(args[0]); if (isErr(nd)) return nd;
        const hy = toText(args[1]); if (isErr(hy)) return hy;
        let start = 1;
        if (args.length === 3) { const s = toNum(args[2]); if (isErr(s)) return VALUE; start = Math.trunc(s); }
        if (start < 1 || start > hy.length + 1) return VALUE;
        if (nd === "") return start;
        if (name === "FIND") { const i = hy.indexOf(nd, start - 1); return i >= 0 ? i + 1 : VALUE; }
        const esc = (c) => c.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        let pat = "";
        for (let j = 0; j < nd.length; j++) {
          const c = nd[j];
          if (c === "~" && j + 1 < nd.length && "?*~".includes(nd[j + 1])) { pat += esc(nd[j + 1]); j++; }
          else if (c === "?") pat += "[\\s\\S]";
          else if (c === "*") pat += "[\\s\\S]*";
          else pat += esc(c);
        }
        const m = new RegExp(pat, "i").exec(hy.slice(start - 1));
        return m ? start + m.index : VALUE;
      }
      case "EXACT": {
        if (args.length !== 2) return VALUE;
        const a = toText(args[0]); if (isErr(a)) return a;
        const b = toText(args[1]); if (isErr(b)) return b;
        return String(a) === String(b);
      }
      case "REPT": {
        if (args.length !== 2) return VALUE;
        const t = toText(args[0]); if (isErr(t)) return t;
        const n = toNum(args[1]); if (isErr(n)) return VALUE;
        const times = Math.trunc(n); if (times < 0) return VALUE;
        const out = String(t).repeat(times);
        return out.length <= 32767 ? out : VALUE;
      }
      case "TRIM": { const t = toText(args[0]); return isErr(t) ? t : t.trim().replace(/ +/g, " "); }
      case "PROPER": { const t = toText(args[0]); return isErr(t) ? t : t.toLowerCase().replace(/(^|[^A-Za-z])([a-z])/g, (m, p, c) => p + c.toUpperCase()); }
      case "NA": return NA;
      default: return NAME;
    }
  }

  function evalFormula(formula, resolve, resolveRange) {
    try { return evaluate(parse(formula), resolve, resolveRange); }
    catch (e) { return NAME; }
  }

  return { parse, evaluate, evalFormula, iterRange, isErr, ERR };
});

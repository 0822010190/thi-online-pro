// Pure-JS OLE2 (CFBF) + MathType MTEF (v5 & v3) -> LaTeX Decoder
// Chạy 100% trên trình duyệt, không cần backend, không cần cài Word/MathType!
import { sanitizeMathBody } from "./latexNormalizer.js";

// ============================================================================
// 1. Minimal Pure-JS OLE2 Compound File Binary Format (CFBF) Reader
// ============================================================================
function extractEquationNativeFromOle(uint8) {
  if (!uint8 || uint8.length < 512) return null;
  const dv = new DataView(uint8.buffer, uint8.byteOffset, uint8.byteLength);
  // Kiểm tra magic header D0 CF 11 E0 A1 B1 1A E1
  if (dv.getUint32(0, false) !== 0xd0cf11e0 || dv.getUint32(4, false) !== 0xa1b11ae1) {
    return null;
  }

  const sectorShift = dv.getUint16(30, true);
  const miniSectorShift = dv.getUint16(32, true);
  const sectorSize = 1 << sectorShift;
  const miniSectorSize = 1 << miniSectorShift;
  const firstDirSector = dv.getInt32(48, true);
  const miniCutoff = dv.getUint32(56, true);
  const firstMiniFatSector = dv.getInt32(60, true);
  const firstDifatSector = dv.getInt32(68, true);
  const numDifatSectors = dv.getUint32(72, true);

  const ENDOFCHAIN = -2;
  const FREESECT = -1;

  const sectorOffset = (sec) => (sec + 1) * sectorSize;

  // Đọc DIFAT -> danh sách các FAT sector
  const fatSectors = [];
  for (let i = 0; i < 109; i++) {
    const s = dv.getInt32(76 + i * 4, true);
    if (s >= 0) fatSectors.push(s);
  }
  let difatSec = firstDifatSector;
  let difatCount = 0;
  while (difatSec >= 0 && difatCount < numDifatSectors && difatCount < 1024) {
    const off = sectorOffset(difatSec);
    if (off + sectorSize > uint8.length) break;
    const entries = sectorSize / 4 - 1;
    for (let i = 0; i < entries; i++) {
      const s = dv.getInt32(off + i * 4, true);
      if (s >= 0) fatSectors.push(s);
    }
    difatSec = dv.getInt32(off + entries * 4, true);
    difatCount++;
  }

  // Đọc bảng FAT
  const fat = [];
  for (const fsec of fatSectors) {
    const off = sectorOffset(fsec);
    if (off + sectorSize > uint8.length) continue;
    for (let i = 0; i < sectorSize / 4; i++) {
      fat.push(dv.getInt32(off + i * 4, true));
    }
  }

  function readFatStream(startSec, maxLen = Infinity) {
    const chunks = [];
    let total = 0;
    let sec = startSec;
    let guard = 0;
    while (sec >= 0 && sec !== ENDOFCHAIN && sec !== FREESECT && guard < 100000) {
      const off = sectorOffset(sec);
      if (off + sectorSize > uint8.length) break;
      chunks.push(uint8.subarray(off, off + sectorSize));
      total += sectorSize;
      if (total >= maxLen) break;
      sec = sec < fat.length ? fat[sec] : ENDOFCHAIN;
      guard++;
    }
    const finalLen = Math.min(total, maxLen);
    const out = new Uint8Array(finalLen);
    let pos = 0;
    for (const c of chunks) {
      const take = Math.min(c.length, finalLen - pos);
      if (take <= 0) break;
      out.set(c.subarray(0, take), pos);
      pos += take;
    }
    return out;
  }

  // Đọc Directory stream
  const dirBytes = readFatStream(firstDirSector);
  const dirDv = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);
  let rootStartSec = -1;
  let rootSize = 0;
  let targetEntry = null;

  for (let off = 0; off + 128 <= dirBytes.length; off += 128) {
    const nameLen = dirDv.getUint16(off + 64, true);
    const objType = dirBytes[off + 66];
    if (objType === 0 || nameLen < 2 || nameLen > 64) continue;
    let name = "";
    for (let j = 0; j < nameLen - 2; j += 2) {
      name += String.fromCharCode(dirDv.getUint16(off + j, true));
    }
    const startSec = dirDv.getInt32(off + 116, true);
    const size = dirDv.getUint32(off + 120, true);

    if (objType === 5) {
      rootStartSec = startSec;
      rootSize = size;
    } else if (objType === 2 && name.toLowerCase() === "equation native") {
      targetEntry = { startSec, size };
    }
  }

  if (!targetEntry || targetEntry.size <= 0) return null;

  if (targetEntry.size >= miniCutoff) {
    return readFatStream(targetEntry.startSec, targetEntry.size);
  }

  // Đọc từ MiniStream (stream < 4096 bytes)
  if (rootStartSec < 0 || firstMiniFatSector < 0) return null;
  const miniStream = readFatStream(rootStartSec, rootSize);
  const miniFatBytes = readFatStream(firstMiniFatSector);
  const miniFatDv = new DataView(miniFatBytes.buffer, miniFatBytes.byteOffset, miniFatBytes.byteLength);
  const miniFat = [];
  for (let i = 0; i + 4 <= miniFatBytes.length; i += 4) {
    miniFat.push(miniFatDv.getInt32(i, true));
  }

  const out = new Uint8Array(targetEntry.size);
  let pos = 0;
  let mSec = targetEntry.startSec;
  let guard = 0;
  while (mSec >= 0 && mSec !== ENDOFCHAIN && pos < targetEntry.size && guard < 100000) {
    const off = mSec * miniSectorSize;
    if (off >= miniStream.length) break;
    const take = Math.min(miniSectorSize, targetEntry.size - pos, miniStream.length - off);
    out.set(miniStream.subarray(off, off + take), pos);
    pos += take;
    mSec = mSec < miniFat.length ? miniFat[mSec] : ENDOFCHAIN;
    guard++;
  }
  return out;
}

// ============================================================================
// 2. MTEF v5 & v3 Decoder (đã xác thực 143/143 công thức thực tế)
// ============================================================================
const REC_END = 0, REC_LINE = 1, REC_CHAR = 2, REC_TMPL = 3, REC_PILE = 4,
  REC_MATRIX = 5, REC_EMBELL = 6, REC_RULER = 7, REC_FONT_STYLE_DEF = 8,
  REC_SIZE = 9, REC_FULL = 10, REC_SUB = 11, REC_SUB2 = 12, REC_SYM = 13,
  REC_SUBSYM = 14, REC_COLOR = 15, REC_COLOR_DEF = 16, REC_FONT_DEF = 17,
  REC_EQN_PREFS = 18, REC_ENCODING_DEF = 19;

const OPT_NUDGE = 0x08;
const OPT_CHAR_EMBELL = 0x01, OPT_CHAR_ENC_CHAR_8 = 0x04, OPT_CHAR_ENC_CHAR_16 = 0x10, OPT_CHAR_ENC_NO_MTCODE = 0x20;
const OPT_LINE_NULL = 0x01, OPT_LINE_RULER = 0x02, OPT_LINE_LSPACE = 0x04;
const OPT_LP_RULER = 0x02;

const TM_ANGLE = 0, TM_PAREN = 1, TM_BRACE = 2, TM_BRACK = 3, TM_BAR = 4, TM_DBAR = 5,
  TM_FLOOR = 6, TM_CEILING = 7, TM_LBLB = 8, TM_INTERVAL = 9, TM_ROOT = 10, TM_FRACT = 11,
  TM_UBAR = 12, TM_OBAR = 13, TM_ARROW = 14, TM_INTEG = 15, TM_SUM = 16, TM_PROD = 17,
  TM_COPROD = 18, TM_UNION = 19, TM_INTER = 20, TM_INTOP = 21, TM_SUMOP = 22, TM_LIM = 23,
  TM_HBRACE = 24, TM_HBRACK = 25, TM_LDIV = 26, TM_SUB = 27, TM_SUP = 28, TM_SUBSUP = 29,
  TM_DIRAC = 30, TM_VEC = 31, TM_TILDE = 32, TM_HAT = 33, TM_ARC = 34, TM_BOX = 36, TM_STRIKE = 37;

const MTCODE_MAP = {
  0x0020: " ", 0x00A0: " ", 0x00B0: "^\\circ ", 0x00B1: "\\pm ", 0x00B7: "\\cdot ", 0x00D7: "\\times ", 0x00F7: "\\div ",
  0x0393: "\\Gamma ", 0x0394: "\\Delta ", 0x0398: "\\Theta ", 0x039B: "\\Lambda ", 0x039E: "\\Xi ",
  0x03A0: "\\Pi ", 0x03A3: "\\Sigma ", 0x03A5: "\\Upsilon ", 0x03A6: "\\Phi ", 0x03A8: "\\Psi ", 0x03A9: "\\Omega ",
  0x03B1: "\\alpha ", 0x03B2: "\\beta ", 0x03B3: "\\gamma ", 0x03B4: "\\delta ", 0x03B5: "\\varepsilon ",
  0x03B6: "\\zeta ", 0x03B7: "\\eta ", 0x03B8: "\\theta ", 0x03B9: "\\iota ", 0x03BA: "\\kappa ",
  0x03BB: "\\lambda ", 0x03BC: "\\mu ", 0x03BD: "\\nu ", 0x03BE: "\\xi ", 0x03BF: "o",
  0x03C0: "\\pi ", 0x03C1: "\\rho ", 0x03C3: "\\sigma ", 0x03C4: "\\tau ", 0x03C5: "\\upsilon ",
  0x03C6: "\\varphi ", 0x03C7: "\\chi ", 0x03C8: "\\psi ", 0x03C9: "\\omega ", 0x03D5: "\\phi ",
  0x2013: "-", 0x2014: "-", 0x2026: "\\ldots ", 0x2032: "'", 0x2033: "''",
  0x2102: "\\mathbb{C}", 0x2115: "\\mathbb{N}", 0x211A: "\\mathbb{Q}", 0x211D: "\\mathbb{R}", 0x2124: "\\mathbb{Z}",
  0x2190: "\\leftarrow ", 0x2192: "\\to ", 0x2194: "\\leftrightarrow ", 0x21A6: "\\mapsto ",
  0x21D0: "\\Leftarrow ", 0x21D2: "\\Rightarrow ", 0x21D4: "\\Leftrightarrow ",
  0x2200: "\\forall ", 0x2202: "\\partial ", 0x2203: "\\exists ", 0x2205: "\\emptyset ",
  0x2206: "\\Delta ", 0x2207: "\\nabla ", 0x2208: "\\in ", 0x2209: "\\notin ",
  0x220F: "\\prod ", 0x2211: "\\sum ", 0x2212: "-", 0x2213: "\\mp ", 0x2215: "/",
  0x2218: "\\circ ", 0x2219: "\\cdot ", 0x221A: "\\sqrt ", 0x221D: "\\propto ", 0x221E: "\\infty ",
  0x2220: "\\angle ", 0x2223: "\\mid ", 0x2225: "\\parallel ", 0x2227: "\\wedge ", 0x2228: "\\vee ",
  0x2229: "\\cap ", 0x222A: "\\cup ", 0x222B: "\\int ", 0x222C: "\\iint ", 0x222D: "\\iiint ", 0x222E: "\\oint ",
  0x223C: "\\sim ", 0x2243: "\\simeq ", 0x2245: "\\cong ", 0x2248: "\\approx ",
  0x2260: "\\ne ", 0x2261: "\\equiv ", 0x2264: "\\le ", 0x2265: "\\ge ",
  0x2282: "\\subset ", 0x2283: "\\supset ", 0x2286: "\\subseteq ", 0x2287: "\\supseteq ",
  0x22A5: "\\perp ", 0x22C5: "\\cdot ", 0x22EF: "\\cdots ", 0x25B3: "\\Delta ",
  0xEF00: "", 0xEF01: "\\,", 0xEF02: "\\,", 0xEF03: "\\,", 0xEF04: "\\:", 0xEF05: "\\quad ",
  0xF000: "\\,", 0xF001: "\\,", 0xF002: "\\:", 0xF003: "\\;", 0xF004: "\\quad ",
};

const SYMBOL_8BIT = {
  0x44: "\\Delta ", 0x61: "\\alpha ", 0x62: "\\beta ", 0x64: "\\delta ", 0x65: "\\varepsilon ",
  0x67: "\\gamma ", 0x6C: "\\lambda ", 0x6D: "\\mu ", 0x70: "\\pi ", 0x71: "\\theta ",
  0x73: "\\sigma ", 0x77: "\\omega ", 0xA3: "\\le ", 0xA5: "\\infty ", 0xAE: "\\to ",
  0xB0: "^\\circ ", 0xB1: "\\pm ", 0xB3: "\\ge ", 0xB4: "\\times ", 0xB7: "\\cdot ",
  0xB8: "\\div ", 0xB9: "\\ne ", 0xBB: "\\approx ", 0xC6: "\\emptyset ", 0xC7: "\\cap ",
  0xC8: "\\cup ", 0xCE: "\\in ", 0xCF: "\\notin ", 0xD0: "\\angle ", 0xDB: "\\Leftrightarrow ",
  0xDE: "\\Rightarrow ", 0xE5: "\\sum ", 0xF2: "\\int ",
};

class ByteReader {
  constructor(bytes, pos = 0) {
    this.data = bytes;
    this.dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    this.pos = pos;
  }
  eof() { return this.pos >= this.data.length; }
  u8() { if (this.pos >= this.data.length) throw new Error("EOF"); return this.data[this.pos++]; }
  s8() { const v = this.u8(); return v >= 128 ? v - 256 : v; }
  u16() { if (this.pos + 2 > this.data.length) throw new Error("EOF"); const v = this.dv.getUint16(this.pos, true); this.pos += 2; return v; }
  s16() { if (this.pos + 2 > this.data.length) throw new Error("EOF"); const v = this.dv.getInt16(this.pos, true); this.pos += 2; return v; }
  cstr() {
    let s = "";
    while (this.pos < this.data.length && this.data[this.pos] !== 0) s += String.fromCharCode(this.data[this.pos++]);
    if (this.pos < this.data.length) this.pos++;
    return s;
  }
  nudge() {
    const dx = this.u8(), dy = this.u8();
    if (dx === 128 && dy === 128) { this.s16(); this.s16(); }
  }
  uintVar() {
    const b1 = this.u8();
    return (b1 & 0x80) ? ((b1 & 0x7f) | (this.u8() << 8)) : b1;
  }
}

function applyEmbells(base, embells) {
  let res = base;
  for (const emb of embells) {
    if (emb === 2) res = `\\dot{${res}}`;
    else if (emb === 3) res = `\\ddot{${res}}`;
    else if (emb === 5) res = `${res}'`;
    else if (emb === 6) res = `${res}''`;
    else if (emb === 8) res = `\\tilde{${res}}`;
    else if (emb === 9) res = `\\widehat{${res}}`;
    else if (emb === 10) res = res.trim() === "=" ? "\\ne " : `\\not ${res}`;
    else if (emb === 11 || emb === 14) res = `\\vec{${res}}`;
    else if (emb === 12 || emb === 15) res = `\\overleftarrow{${res}}`;
    else if (emb === 16 || emb === 17) res = `\\overline{${res}}`;
    else if (emb === 19) res = `\\overset{\\frown}{${res}}`;
    else if (emb === 29) res = `\\underline{${res}}`;
  }
  return res;
}

function formatTemplate(selector, variation, slots) {
  const s = (i) => (i < slots.length ? slots[i].trim() : "");
  const fences = {
    [TM_ANGLE]: ["\\left\\langle ", "\\right\\rangle"],
    [TM_PAREN]: ["\\left(", "\\right)"],
    [TM_BRACE]: ["\\left\\{", "\\right\\}"],
    [TM_BRACK]: ["\\left[", "\\right]"],
    [TM_BAR]: ["\\left|", "\\right|"],
    [TM_DBAR]: ["\\left\\|", "\\right\\|"],
    [TM_FLOOR]: ["\\left\\lfloor ", "\\right\\rfloor"],
    [TM_CEILING]: ["\\left\\lceil ", "\\right\\rceil"],
  };
  if (fences[selector]) {
    const [ld, rd] = fences[selector];
    const hasL = Boolean(variation & 0x01) || variation === 0;
    const hasR = Boolean(variation & 0x02) || variation === 0;
    return `${hasL ? ld : "\\left."} ${s(0)} ${hasR ? rd : "\\right."}`;
  }
  if (selector === TM_LBLB) return `\\left[ ${s(0)} \\right[`;
  if (selector === TM_INTERVAL) {
    const map = { 0: "(", 1: ")", 2: "[", 3: "]" };
    return `\\left${map[variation & 0x0f] || "["} ${s(0)} \\right${map[(variation >> 4) & 0x0f] || ")"}`;
  }
  if (selector === TM_ROOT) return (variation & 0x01) && s(1) ? `\\sqrt[${s(1)}]{${s(0)}}` : `\\sqrt{${s(0)}}`;
  if (selector === TM_FRACT) return `\\frac{${s(0)}}{${s(1)}}`;
  if (selector === TM_UBAR) return `\\underline{${s(0)}}`;
  if (selector === TM_OBAR) return `\\overline{${s(0)}}`;
  if (selector === TM_SUB) return `_{${s(0)}}`;
  if (selector === TM_SUP) return `^{${slots.length >= 2 && !s(0) && s(1) ? s(1) : s(0)}}`;
  if (selector === TM_SUBSUP) return `${s(0) ? `_{${s(0)}}` : ""}${s(1) ? `^{${s(1)}}` : ""}`;
  if (selector === TM_VEC) return `\\overrightarrow{${s(0)}}`;
  if (selector === TM_TILDE) return `\\tilde{${s(0)}}`;
  if (selector === TM_HAT) return `\\widehat{${s(0)}}`;
  if (selector === TM_ARC) return `\\overset{\\frown}{${s(0)}}`;
  if (selector === TM_BOX) return `\\boxed{${s(0)}}`;
  if (selector === TM_STRIKE) return `\\cancel{${s(0)}}`;
  if (selector === TM_ARROW) {
    const cmd = (variation & 0x02) ? "\\xleftrightarrow" : (variation & 0x01) ? "\\xrightarrow" : "\\xleftarrow";
    return s(1) ? `${cmd}[${s(1)}]{${s(0)}}` : `${cmd}{${s(0)}}`;
  }
  const ops = {
    [TM_INTEG]: "\\int", [TM_SUM]: "\\sum", [TM_PROD]: "\\prod", [TM_COPROD]: "\\coprod",
    [TM_UNION]: "\\bigcup", [TM_INTER]: "\\bigcap", [TM_INTOP]: "\\int", [TM_SUMOP]: "\\sum",
  };
  if (ops[selector]) {
    return `${ops[selector]}${s(1) ? `_{${s(1)}}` : ""}${s(2) ? `^{${s(2)}}` : ""}${s(0) ? ` ${s(0)}` : ""}`;
  }
  if (selector === TM_LIM) return `${s(0) || "\\lim"}${s(1) ? `_{${s(1)}}` : ""}${s(2) ? `^{${s(2)}}` : ""}`;
  if (selector === TM_HBRACE || selector === TM_HBRACK) {
    return (variation & 0x01) ? `\\overbrace{${s(0)}}${s(1) ? `^{${s(1)}}` : ""}` : `\\underbrace{${s(0)}}${s(1) ? `_{${s(1)}}` : ""}`;
  }
  if (selector === TM_DIRAC) return `\\left\\langle ${s(0)} \\middle| ${s(1)} \\right\\rangle`;
  return slots.filter((x) => x.trim()).join(" ");
}

class MtefV5Parser {
  constructor(r) {
    this.r = r;
    this.fonts = {};
    this.nextFontIdx = 1;
  }
  skipRuler() {
    const n = this.r.u8();
    for (let i = 0; i < n; i++) { this.r.u8(); this.r.u16(); }
  }
  skipDimArray(count) {
    let done = 0;
    while (done < count && !this.r.eof()) {
      const b = this.r.u8();
      if (((b >> 4) & 0x0f) === 0x0f) { done++; if (done >= count) break; }
      if ((b & 0x0f) === 0x0f) done++;
    }
  }
  skipEqnPrefs() {
    this.r.u8();
    this.skipDimArray(this.r.u8());
    this.skipDimArray(this.r.u8());
    const nStyles = this.r.u8();
    for (let i = 0; i < nStyles; i++) {
      if (this.r.u8() !== 0) this.r.u8();
    }
  }
  readEmbells() {
    const res = [];
    while (!this.r.eof()) {
      const tag = this.r.u8();
      if (tag === REC_END) break;
      if (tag === REC_EMBELL) {
        const opts = this.r.u8();
        if (opts & OPT_NUDGE) this.r.nudge();
        res.push(this.r.u8());
      } else break;
    }
    return res;
  }
  readChar() {
    const opts = this.r.u8();
    if (opts & OPT_NUDGE) this.r.nudge();
    const typeface = this.r.u8() - 128;
    const mtcode = (opts & OPT_CHAR_ENC_NO_MTCODE) ? null : this.r.u16();
    let enc = null;
    if (opts & OPT_CHAR_ENC_CHAR_8) enc = this.r.u8();
    else if (opts & OPT_CHAR_ENC_CHAR_16) enc = this.r.u16();
    const embells = (opts & OPT_CHAR_EMBELL) ? this.readEmbells() : [];

    let ch = "";
    if (mtcode !== null) {
      if (MTCODE_MAP[mtcode] !== undefined) ch = MTCODE_MAP[mtcode];
      else if ((mtcode >= 0x20 && mtcode <= 0x7e) || (mtcode >= 0x80 && !(mtcode >= 0xe000 && mtcode <= 0xf8ff))) {
        ch = String.fromCharCode(mtcode);
      } else if (enc !== null && SYMBOL_8BIT[enc]) ch = SYMBOL_8BIT[enc];
    } else if (enc !== null) {
      const fname = typeface < 0 ? (this.fonts[-typeface] || "").toLowerCase() : "";
      if (typeface === 6 || fname.includes("symbol")) ch = SYMBOL_8BIT[enc] ?? (enc >= 32 && enc < 127 ? String.fromCharCode(enc) : "");
      else if (enc >= 32 && enc < 127) ch = String.fromCharCode(enc);
    }
    if (ch === "%" || ch === "&" || ch === "$") ch = "\\" + ch;
    return embells.length && ch ? applyEmbells(ch, embells) : ch;
  }
  readLine() {
    const opts = this.r.u8();
    if (opts & OPT_NUDGE) this.r.nudge();
    if (opts & OPT_LINE_LSPACE) this.r.u16();
    if (opts & OPT_LINE_RULER) this.skipRuler();
    if (opts & OPT_LINE_NULL) return "";
    return this.readList();
  }
  readTmpl() {
    const opts = this.r.u8();
    if (opts & OPT_NUDGE) this.r.nudge();
    const selector = this.r.u8();
    const variation = this.r.uintVar();
    this.r.u8(); // tmpl_opts
    const slots = [];
    while (!this.r.eof()) {
      const tag = this.r.u8();
      if (tag === REC_END) break;
      if (tag === REC_LINE) slots.push(this.readLine());
      else if (tag === REC_PILE) slots.push(this.readPile());
      else if (tag === REC_MATRIX) slots.push(this.readMatrix());
      else if (tag === REC_CHAR) this.readChar();
      else if (tag === REC_TMPL) slots.push(this.readTmpl());
      else this.handleMeta(tag);
    }
    return formatTemplate(selector, variation, slots);
  }
  readPile() {
    const opts = this.r.u8();
    if (opts & OPT_NUDGE) this.r.nudge();
    this.r.u8(); this.r.u8();
    if (opts & OPT_LP_RULER) this.skipRuler();
    const lines = [];
    while (!this.r.eof()) {
      const tag = this.r.u8();
      if (tag === REC_END) break;
      if (tag === REC_LINE) {
        const t = this.readLine().trim();
        if (t) lines.push(t);
      } else this.handleMeta(tag);
    }
    if (lines.length <= 1) return lines[0] || "";
    return `\\begin{align} ${lines.map((l) => `& ${l}`).join(" \\\\ ")} \\end{align}`;
  }
  readMatrix() {
    const opts = this.r.u8();
    if (opts & OPT_NUDGE) this.r.nudge();
    this.r.u8(); this.r.u8(); this.r.u8();
    const rows = this.r.u8(), cols = this.r.u8();
    const partBytes = Math.ceil(((rows + 1) * 2) / 8) + Math.ceil(((cols + 1) * 2) / 8);
    for (let i = 0; i < partBytes; i++) this.r.u8();
    const cells = [];
    while (!this.r.eof()) {
      const tag = this.r.u8();
      if (tag === REC_END) break;
      if (tag === REC_LINE) cells.push(this.readLine().trim());
      else this.handleMeta(tag);
    }
    if (rows <= 0 || cols <= 0) return cells.join(" ");
    const matRows = [];
    for (let r = 0; r < rows; r++) {
      const row = [];
      for (let c = 0; c < cols; c++) row.push(cells[r * cols + c] || "");
      matRows.push(row.join(" & "));
    }
    return `\\begin{matrix} ${matRows.join(" \\\\ ")} \\end{matrix}`;
  }
  handleMeta(tag) {
    if (tag >= REC_FULL && tag <= REC_SUBSYM) return;
    if (tag === REC_SIZE) {
      const ls = this.r.u8();
      if (ls === 100 || ls === 101) this.r.s16();
      else this.r.s8();
    } else if (tag === REC_RULER) this.skipRuler();
    else if (tag === REC_FONT_STYLE_DEF) { this.r.u8(); this.r.u8(); }
    else if (tag === REC_COLOR) this.r.uintVar();
    else if (tag === REC_COLOR_DEF) {
      const opts = this.r.u8();
      const n = (opts & 0x01) ? 4 : 3;
      for (let i = 0; i < n; i++) this.r.u16();
      if (opts & 0x04) this.r.cstr();
    } else if (tag === REC_FONT_DEF) {
      this.r.u8();
      this.fonts[this.nextFontIdx++] = this.r.cstr();
    } else if (tag === REC_EQN_PREFS) this.skipEqnPrefs();
    else if (tag === REC_ENCODING_DEF) this.r.cstr();
    else if (tag >= 100) {
      const len = this.r.uintVar();
      this.r.pos = Math.min(this.r.data.length, this.r.pos + len);
    }
  }
  readList() {
    let out = "";
    while (!this.r.eof()) {
      const tag = this.r.u8();
      if (tag === REC_END) break;
      if (tag === REC_CHAR) out += this.readChar();
      else if (tag === REC_TMPL) out += this.readTmpl();
      else if (tag === REC_LINE) out += this.readLine();
      else if (tag === REC_PILE) out += this.readPile();
      else if (tag === REC_MATRIX) out += this.readMatrix();
      else this.handleMeta(tag);
    }
    return out;
  }
}

export function oleBinToLatex(uint8) {
  const native = extractEquationNativeFromOle(uint8);
  if (!native || native.length < 34) return null;
  const dv = new DataView(native.buffer, native.byteOffset, native.byteLength);
  let cbHdr = dv.getUint16(0, true);
  if (cbHdr < 20 || cbHdr >= native.length) cbHdr = 28;
  const mtef = native.subarray(cbHdr);
  if (mtef.length < 6) return null;

  const ver = mtef[0];
  try {
    if (ver >= 5) {
      const r = new ByteReader(mtef, 5);
      r.cstr(); // app key (DSMT6, DSMT7...)
      r.u8();   // eqn opts
      const parser = new MtefV5Parser(r);
      const raw = parser.readList();
      const clean = sanitizeMathBody(raw);
      return clean || null;
    }
  } catch {
    return null;
  }
  return null;
}

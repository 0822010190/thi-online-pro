// Bộ đọc & phân tách đề thi Word (.docx) 100% trên trình duyệt bằng JSZip + DOMParser
// Hỗ trợ: MathType OLE gốc (MTEF), Word Equation (OMML), LaTeX ($...$), Bảng số liệu LaTeX,
// Đáp án gạch chân (4PA & Đúng/Sai), câu có & không lời giải, và tách ảnh tự động!
import { normalizeShortAnswer, normalizeTextWithLatex, wrapDisplaystyle } from "./latexNormalizer.js";
import { oleBinToLatex } from "./oleMtef.js";
import { ommlElementToLatex } from "./ommlToLatex.js";

function localName(el) {
  return el?.localName || (el?.tagName ? el.tagName.split(":").pop() : "");
}

function getAttr(el, name) {
  if (!el) return "";
  for (const a of el.attributes) {
    const ln = a.localName || a.name.split(":").pop();
    if (ln === name) return a.value;
  }
  return "";
}

function isRedHex(hex) {
  if (!hex || hex.length !== 6) return false;
  const r = parseInt(hex.slice(0, 2), 16);
  const g = parseInt(hex.slice(2, 4), 16);
  const b = parseInt(hex.slice(4, 6), 16);
  return r >= 150 && g <= 90 && b <= 90;
}

function findDirectChild(el, name) {
  for (const ch of el.children) {
    if (localName(ch) === name) return ch;
  }
  return null;
}

function findDirectChildren(el, name) {
  const out = [];
  for (const ch of el.children) {
    if (localName(ch) === name) out.push(ch);
  }
  return out;
}

function findDescendants(el, name) {
  const out = [];
  const walk = (node) => {
    for (const ch of node.children) {
      if (localName(ch) === name) out.push(ch);
      walk(ch);
    }
  };
  walk(el);
  return out;
}

function parseStyles(xmlStr) {
  const map = {};
  if (!xmlStr) return map;
  const doc = new DOMParser().parseFromString(xmlStr, "application/xml");
  for (const st of findDescendants(doc.documentElement, "style")) {
    const sid = getAttr(st, "styleId");
    const rpr = findDirectChild(st, "rPr");
    if (!sid || !rpr) continue;
    const uEl = findDirectChild(rpr, "u");
    const cEl = findDirectChild(rpr, "color");
    const bEl = findDirectChild(rpr, "b");
    map[sid] = {
      underlined: uEl ? (getAttr(uEl, "val") || "single").toLowerCase() !== "none" : false,
      red: cEl ? isRedHex((getAttr(cEl, "val") || "").toUpperCase()) : false,
      bold: bEl ? !["0", "false"].includes((getAttr(bEl, "val") || "true").toLowerCase()) : false,
    };
  }
  return map;
}

function parseRels(xmlStr) {
  const map = {};
  if (!xmlStr) return map;
  const doc = new DOMParser().parseFromString(xmlStr, "application/xml");
  for (const rel of doc.documentElement.children) {
    const id = rel.getAttribute("Id");
    const target = rel.getAttribute("Target");
    if (id && target) {
      let norm = target.replace(/^\/+/, "");
      if (!norm.startsWith("word/")) norm = "word/" + norm.replace(/^\.\//, "");
      map[id] = norm;
    }
  }
  return map;
}

function extractRunFormat(rEl, styleMap) {
  let underlined = false, red = false, bold = false, highlighted = false, vertAlign = "";
  const rpr = findDirectChild(rEl, "rPr");
  if (!rpr) return { underlined, red, bold, highlighted, vertAlign };

  const rStyle = findDirectChild(rpr, "rStyle");
  if (rStyle) {
    const st = styleMap[getAttr(rStyle, "val")];
    if (st) { underlined = st.underlined; red = st.red; bold = st.bold; }
  }
  const uEl = findDirectChild(rpr, "u");
  if (uEl) underlined = (getAttr(uEl, "val") || "single").toLowerCase() !== "none";
  const cEl = findDirectChild(rpr, "color");
  if (cEl && isRedHex((getAttr(cEl, "val") || "").toUpperCase())) red = true;
  const bEl = findDirectChild(rpr, "b");
  if (bEl) bold = !["0", "false"].includes((getAttr(bEl, "val") || "true").toLowerCase());
  const hlEl = findDirectChild(rpr, "highlight");
  if (hlEl && (getAttr(hlEl, "val") || "").toLowerCase() !== "none") highlighted = true;
  const vaEl = findDirectChild(rpr, "vertAlign");
  if (vaEl) vertAlign = (getAttr(vaEl, "val") || "").toLowerCase();

  return { underlined, red, bold, highlighted, vertAlign };
}

function mergeParagraphs(plist) {
  if (!plist.length) return { text: "", spans: [], images: [] };
  let text = "";
  const spans = [];
  const images = [];
  let offset = 0;
  plist.forEach((p, idx) => {
    if (idx > 0) { text += "\n"; offset += 1; }
    text += p.text;
    for (const sp of p.spans) {
      spans.push({ ...sp, start: sp.start + offset, end: sp.end + offset });
    }
    images.push(...p.images);
    offset += p.text.length;
  });
  return { text, spans, images };
}

function hasFormatInRange(richP, start, end, attr) {
  for (const sp of richP.spans) {
    if (sp.end <= start || sp.start >= end) continue;
    if (sp[attr]) return true;
  }
  return false;
}

function cellToLatexArrayCell(rawText) {
  const s = (rawText || "").replace(/\n/g, " ").replace(/\s+/g, " ").trim();
  if (!s) return "";
  if (/^[-+]?\d+(?:[.,]\d+)?$|^\?$|^-$/.test(s)) return s;
  const tokens = s.split(/((?<!\\)\$[^\$]+?(?<!\\)\$)/g);
  const out = [];
  for (const tok of tokens) {
    if (!tok) continue;
    if (tok.startsWith("$") && tok.endsWith("$") && tok.length >= 2) {
      const inner = tok.slice(1, -1).trim().replace(/^\\displaystyle\s*/, "");
      if (inner) out.push(inner);
    } else {
      const esc = tok
        .replace(/\\/g, "\\textbackslash ")
        .replace(/%/g, "\\%")
        .replace(/&/g, "\\&")
        .replace(/_/g, "\\_")
        .replace(/#/g, "\\#")
        .replace(/\{/g, "\\{")
        .replace(/\}/g, "\\}")
        .trim();
      if (esc) out.push(`\\text{${esc}}`);
    }
  }
  return out.join(" ");
}

function buildLatexArrayTable(parsedRows) {
  if (!parsedRows.length) return { latex: "", images: [] };
  const maxCols = Math.max(...parsedRows.map((r) => r.reduce((acc, c) => acc + c.span, 0)));
  if (maxCols <= 0) return { latex: "", images: [] };
  const allImgs = [];
  const colSpec = "|" + "c|".repeat(maxCols);
  const latexRows = [];
  for (const row of parsedRows) {
    const cells = [];
    let used = 0;
    for (const { cell, span } of row) {
      allImgs.push(...cell.images);
      const cellLatex = cellToLatexArrayCell(cell.text);
      cells.push(span > 1 ? `\\multicolumn{${span}}{|c|}{${cellLatex}}` : cellLatex);
      used += span;
    }
    while (used < maxCols) { cells.push(""); used++; }
    latexRows.push(cells.join(" & "));
  }
  return {
    latex: `$$\\begin{array}{${colSpec}} \\hline ${latexRows.join(" \\\\ \\hline ")} \\\\ \\hline \\end{array}$$`,
    images: allImgs,
  };
}

function uint8ToDataUrl(u8, ext) {
  const mimeMap = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp" };
  const mime = mimeMap[ext.toLowerCase()] || "image/png";
  let bin = "";
  const chunk = 0x8000;
  for (let i = 0; i < u8.length; i += chunk) {
    bin += String.fromCharCode(...u8.subarray(i, i + chunk));
  }
  return { dataUrl: `data:${mime};base64,${btoa(bin)}`, mime, blob: new Blob([u8], { type: mime }) };
}

const RE_PART_1 = /^\s*(?:PHẦN\s*(?:I|1)\b|I\.\s*(?:TRẮC\s*NGHIỆM|CÂU\s*TRẮC\s*NGHIỆM))/i;
const RE_PART_2 = /^\s*(?:PHẦN\s*(?:II|2)\b|II\.\s*(?:TRẮC\s*NGHIỆM\s*ĐÚNG|ĐÚNG\s*[-/]\s*SAI))/i;
const RE_PART_3 = /^\s*(?:PHẦN\s*(?:III|3)\b|III\.\s*(?:TRẢ\s*LỜI\s*NGẮN|TỰ\s*LUẬN\s*NGẮN))/i;
const RE_Q_START = /^\s*(?:Câu|Bài)\s*(\d+)\s*[\.:\)]?\s*([\s\S]*)$/i;
const RE_SOL_HDR = /^\s*(?:Lời\s*giải|Hướng\s*dẫn\s*giải|Hướng\s*dẫn|HD\s*giải|HD|Giải)\s*[:\.]?\s*([\s\S]*)$/i;
const RE_OPT_4PA = /(?:^|(?<=[\s\t]))([ABCD])\s*[\.\)]\s+/g;
const RE_OPT_DS = /(?:^|(?<=[\s\t]))([abcd])\s*[\)\.]\s+/g;
const RE_CHON_4PA = /(?:Chọn|Đáp\s*án(?:\s*đúng)?|ĐA|Key)\s*[:\-]?\s*(?:đáp\s*án\s*)?([ABCD])\b/gi;
const RE_DAP_SO = /(?:Đáp\s*số|Đáp\s*án|Kết\s*quả|KQ|Trả\s*lời|Key)\s*[:\-=]\s*([^\n]+)/gi;

function extractOrderedMarkers(merged, regex, expected) {
  const re = new RegExp(regex.source, regex.flags);
  const all = [];
  let m;
  while ((m = re.exec(merged.text)) !== null) {
    all.push({ letter: m[1], start: m.index, end: m.index + m[0].length });
  }
  if (all.length < expected.length) return null;
  const cands = [];
  for (let i = 0; i < all.length; i++) {
    if (all[i].letter !== expected[0]) continue;
    const seq = [all[i]];
    let need = 1;
    for (let j = i + 1; j < all.length; j++) {
      if (all[j].letter === expected[need]) {
        seq.push(all[j]);
        need++;
        if (need === expected.length) break;
      }
    }
    if (seq.length === expected.length) cands.push(seq);
  }
  if (!cands.length) return null;
  const best = cands[cands.length - 1];
  return best.map((item, idx) => ({
    ...item,
    cEnd: idx + 1 < best.length ? best[idx + 1].start : merged.text.length,
  }));
}

function stripQuestionPrefix(firstP) {
  const m = RE_Q_START.exec(firstP.text);
  if (!m) return { qNum: "", para: firstP };
  const qNum = m[1];
  const rest = m[2];
  const prefixLen = firstP.text.length - rest.length;
  const spans = firstP.spans
    .filter((sp) => sp.end > prefixLen)
    .map((sp) => ({ ...sp, start: Math.max(0, sp.start - prefixLen), end: Math.max(0, sp.end - prefixLen) }));
  return { qNum, para: { text: rest, spans, images: [...firstP.images] } };
}

function splitQuestionAndSolution(paras) {
  for (let i = 0; i < paras.length; i++) {
    const m = RE_SOL_HDR.exec(paras[i].text);
    if (m) {
      const rest = m[1];
      const sol = [];
      if (rest.trim() || paras[i].images.length) {
        const prefixLen = paras[i].text.length - rest.length;
        const spans = paras[i].spans
          .filter((sp) => sp.end > prefixLen)
          .map((sp) => ({ ...sp, start: Math.max(0, sp.start - prefixLen), end: Math.max(0, sp.end - prefixLen) }));
        sol.push({ text: rest.replace(/^\s+/, ""), spans, images: [...paras[i].images] });
      }
      sol.push(...paras.slice(i + 1));
      return { qParas: paras.slice(0, i), solParas: sol };
    }
  }
  return { qParas: paras, solParas: [] };
}

function detect4PAAnswer(mergedQ, markers, solText, qNum, answerTable) {
  const uLabel = markers.filter((mk) => hasFormatInRange(mergedQ, mk.start, mk.end, "underlined")).map((mk) => mk.letter);
  if (uLabel.length === 1) return uLabel[0];
  const uBody = markers.filter((mk) => hasFormatInRange(mergedQ, mk.start, mk.cEnd, "underlined")).map((mk) => mk.letter);
  if (uBody.length === 1) return uBody[0];
  for (const attr of ["red", "highlighted"]) {
    const h1 = markers.filter((mk) => hasFormatInRange(mergedQ, mk.start, mk.end, attr)).map((mk) => mk.letter);
    if (h1.length === 1) return h1[0];
    const h2 = markers.filter((mk) => hasFormatInRange(mergedQ, mk.start, mk.cEnd, attr)).map((mk) => mk.letter);
    if (h2.length === 1) return h2[0];
  }
  if (solText) {
    const matches = [...solText.matchAll(RE_CHON_4PA)];
    if (matches.length) return matches[matches.length - 1][1].toUpperCase();
  }
  return answerTable[qNum] || "";
}

function detectDSAnswers(mergedQ, markers, solText) {
  const uMap = {};
  for (const mk of markers) uMap[mk.letter] = hasFormatInRange(mergedQ, mk.start, mk.end, "underlined");
  if (Object.values(uMap).some(Boolean)) {
    return ["a", "b", "c", "d"].map((c) => (uMap[c] ? "Đ" : "S"));
  }
  for (const attr of ["underlined", "red", "highlighted"]) {
    const map = {};
    for (const mk of markers) map[mk.letter] = hasFormatInRange(mergedQ, mk.start, mk.cEnd, attr);
    if (Object.values(map).some(Boolean)) {
      return ["a", "b", "c", "d"].map((c) => (map[c] ? "Đ" : "S"));
    }
  }
  const ans = {};
  if (solText) {
    for (const ch of ["a", "b", "c", "d"]) {
      const m = solText.match(new RegExp(`(?:^|\\n)\\s*${ch}\\s*[\\)\\.]\\s*([^\\n]+)`, "i"));
      if (m) {
        if (/(?:\(\s*Đúng\s*\)|\(\s*Đ\s*\)|\bĐúng\b|Mệnh\s*đề\s*đúng)/i.test(m[1])) ans[ch] = "Đ";
        else if (/(?:\(\s*Sai\s*\)|\(\s*S\s*\)|\bSai\b|Mệnh\s*đề\s*sai)/i.test(m[1])) ans[ch] = "S";
      }
    }
  }
  return ["a", "b", "c", "d"].map((c) => ans[c] || "");
}

function detectShortAnswer(mergedQ, solParas, solText) {
  for (const src of [solText, mergedQ.text]) {
    if (!src) continue;
    const ms = [...src.matchAll(RE_DAP_SO)];
    if (ms.length) return normalizeShortAnswer(ms[ms.length - 1][1]);
  }
  for (const list of [solParas, [mergedQ]]) {
    if (!list.length) continue;
    const last = list[list.length - 1];
    for (let i = last.spans.length - 1; i >= 0; i--) {
      const sp = last.spans[i];
      if (sp.underlined) {
        const cand = normalizeShortAnswer(last.text.slice(sp.start, sp.end));
        if (/^-?\d+(?:\.\d+)?$/.test(cand)) return cand;
      }
    }
  }
  return "";
}

/**
 * Hàm chính: Đọc file .docx (File / ArrayBuffer) hoàn toàn trên trình duyệt.
 * Yêu cầu window.JSZip đã được nạp.
 */
export async function parseDocxFile(fileOrBuffer, fileName = "De_Thi.docx") {
  const JSZip = window.JSZip;
  if (!JSZip) throw new Error("Thư viện JSZip chưa được tải.");
  const zip = await JSZip.loadAsync(fileOrBuffer);

  const docXmlStr = await zip.file("word/document.xml")?.async("string");
  if (!docXmlStr) throw new Error("File .docx không hợp lệ (thiếu word/document.xml).");
  const relsXmlStr = await zip.file("word/_rels/document.xml.rels")?.async("string");
  const stylesXmlStr = await zip.file("word/styles.xml")?.async("string");

  const rels = parseRels(relsXmlStr);
  const styles = parseStyles(stylesXmlStr);
  const stats = { ommlCount: 0, mathtypeCount: 0, mathtypeFailed: 0, imageCount: 0 };

  // Pre-load binary OLE & media files được tham chiếu
  const oleCache = {};
  const mediaCache = {};
  for (const [rid, target] of Object.entries(rels)) {
    const f = zip.file(target);
    if (!f) continue;
    if (target.includes("embeddings/")) {
      oleCache[rid] = await f.async("uint8array");
    } else if (target.includes("media/")) {
      const u8 = await f.async("uint8array");
      const ext = (target.split(".").pop() || "png").toLowerCase();
      mediaCache[rid] = { u8, ext };
    }
  }

  let imgTokenCounter = 0;

  function parseParagraph(pEl) {
    let text = "";
    const spans = [];
    const images = [];

    const append = (txt, fmt = {}) => {
      if (!txt) return;
      const start = text.length;
      text += txt;
      if (fmt.underlined || fmt.red || fmt.bold || fmt.highlighted) {
        spans.push({ start, end: text.length, ...fmt });
      }
    };

    const handleDrawing = (node) => {
      const rids = [];
      for (const b of findDescendants(node, "blip")) {
        const rid = getAttr(b, "embed") || getAttr(b, "link");
        if (rid) rids.push(rid);
      }
      if (!rids.length) {
        for (const im of findDescendants(node, "imagedata")) {
          const rid = getAttr(im, "id");
          if (rid) rids.push(rid);
        }
      }
      for (const rid of rids) {
        const media = mediaCache[rid];
        if (!media) continue;
        imgTokenCounter++;
        const token = `__IMG_TOKEN_${imgTokenCounter}__`;
        const { dataUrl, mime, blob } = uint8ToDataUrl(media.u8, media.ext);
        images.push({ token, ext: media.ext, dataUrl, mime, blob });
        append(` ${token} `);
      }
    };

    const handleObject = (objEl, fmt) => {
      const oles = findDescendants(objEl, "OLEObject");
      if (oles.length) {
        const oleEl = oles[0];
        const progId = (oleEl.getAttribute("ProgID") || "").toLowerCase();
        const rid = getAttr(oleEl, "id");
        if (rid && oleCache[rid] && (!progId || progId.includes("equation") || progId.includes("dsmt") || progId.includes("mathtype"))) {
          const latex = oleBinToLatex(oleCache[rid]);
          if (latex) {
            stats.mathtypeCount++;
            append(wrapDisplaystyle(latex), fmt);
            return;
          } else {
            stats.mathtypeFailed++;
            append("[CONG_THUC_MATHTYPE_LOI]", fmt);
            return;
          }
        }
      }
      handleDrawing(objEl);
    };

    const walk = (node) => {
      const tag = localName(node);
      if (tag === "oMath" || tag === "oMathPara") {
        const latex = ommlElementToLatex(node);
        if (latex) {
          stats.ommlCount++;
          append(wrapDisplaystyle(latex));
        }
        return;
      }
      if (tag === "r") {
        const fmt = extractRunFormat(node, styles);
        for (const ch of node.children) {
          const ctag = localName(ch);
          if (ctag === "t") {
            const t = ch.textContent || "";
            if (!t) continue;
            if (fmt.vertAlign === "superscript") append(`$\\displaystyle ^{${t}}$`, fmt);
            else if (fmt.vertAlign === "subscript") append(`$\\displaystyle _{${t}}$`, fmt);
            else append(t, fmt);
          } else if (ctag === "tab") append("\t", fmt);
          else if (ctag === "br" || ctag === "cr") append("\n", fmt);
          else if (ctag === "object") handleObject(ch, fmt);
          else if (ctag === "drawing" || ctag === "pict") handleDrawing(ch);
        }
        return;
      }
      if (tag === "del") return;
      for (const ch of node.children) walk(ch);
    };

    for (const ch of pEl.children) walk(ch);
    return { text, spans, images };
  }

  function tryParseAnswerTable(tblEl) {
    const rowsTxt = [];
    for (const tr of findDirectChildren(tblEl, "tr")) {
      const r = [];
      for (const tc of findDirectChildren(tr, "tc")) {
        const ps = findDirectChildren(tc, "p").map((p) => parseParagraph(p).text.trim()).filter(Boolean);
        r.push(ps.join(" ").trim());
      }
      if (r.some(Boolean)) rowsTxt.push(r);
    }
    if (rowsTxt.length < 2) return {};
    const found = {};
    for (let i = 0; i < rowsTxt.length - 1; i += 2) {
      const rNum = rowsTxt[i], rAns = rowsTxt[i + 1];
      if (rNum.length !== rAns.length || rNum.length < 3) continue;
      let matches = 0;
      const local = {};
      for (let k = 0; k < rNum.length; k++) {
        const km = rNum[k].match(/^(?:Câu\s*)?(\d+)\.?$/i);
        const vm = rAns[k].trim().toUpperCase().match(/^([ABCD])$/);
        if (km && vm) { local[km[1]] = vm[1]; matches++; }
      }
      if (matches >= Math.max(3, Math.floor(rNum.length / 2))) Object.assign(found, local);
    }
    return found;
  }

  const doc = new DOMParser().parseFromString(docXmlStr, "application/xml");
  const body = findDirectChild(doc.documentElement, "body");
  const paragraphs = [];
  const answerTable = {};

  for (const ch of body.children) {
    const tag = localName(ch);
    if (tag === "p") {
      const rp = parseParagraph(ch);
      if (rp.text.trim() || rp.images.length) paragraphs.push(rp);
    } else if (tag === "tbl") {
      const tblAns = tryParseAnswerTable(ch);
      if (Object.keys(tblAns).length) {
        Object.assign(answerTable, tblAns);
      } else {
        const parsedRows = [];
        let isOptionTbl = false;
        for (const tr of findDirectChildren(ch, "tr")) {
          const rCells = [];
          for (const tc of findDirectChildren(tr, "tc")) {
            let span = 1;
            const tcPr = findDirectChild(tc, "tcPr");
            if (tcPr) {
              const gs = findDirectChild(tcPr, "gridSpan");
              if (gs) span = Math.max(1, parseInt(getAttr(gs, "val") || "1", 10) || 1);
            }
            const ps = findDirectChildren(tc, "p").map((p) => parseParagraph(p)).filter((p) => p.text.trim() || p.images.length);
            const mc = ps.length ? mergeParagraphs(ps) : { text: "", spans: [], images: [] };
            if (/^\s*(?:[ABCD]\s*[\.\)]|[abcd]\s*\))\s*/.test(mc.text)) isOptionTbl = true;
            rCells.push({ cell: mc, span });
          }
          if (rCells.some((c) => c.cell.text.trim() || c.cell.images.length)) parsedRows.push(rCells);
        }
        if (isOptionTbl) {
          for (const row of parsedRows) {
            for (const { cell } of row) {
              if (cell.text.trim() || cell.images.length) paragraphs.push(cell);
            }
          }
        } else {
          const { latex, images } = buildLatexArrayTable(parsedRows);
          if (latex) paragraphs.push({ text: latex, spans: [], images });
        }
      }
    }
  }

  // Gom từng khối câu hỏi
  let curPart = null;
  const blocks = [];
  let curBlock = [];
  let curBlockPart = null;

  for (const p of paragraphs) {
    const st = p.text.trim();
    if (!st && !p.images.length) continue;
    if (RE_PART_3.test(st)) { if (curBlock.length) blocks.push([curBlockPart, curBlock]); curBlock = []; curPart = 3; continue; }
    if (RE_PART_2.test(st)) { if (curBlock.length) blocks.push([curBlockPart, curBlock]); curBlock = []; curPart = 2; continue; }
    if (RE_PART_1.test(st)) { if (curBlock.length) blocks.push([curBlockPart, curBlock]); curBlock = []; curPart = 1; continue; }
    if (/^\s*[-—*=]*\s*(?:HẾT|BẢNG\s*ĐÁP\s*ÁN)\s*[-—*=]*\s*$/i.test(st)) {
      if (curBlock.length) blocks.push([curBlockPart, curBlock]);
      curBlock = [];
      continue;
    }
    if (RE_Q_START.test(st)) {
      if (curBlock.length) blocks.push([curBlockPart, curBlock]);
      curBlock = [p];
      curBlockPart = curPart;
    } else if (curBlock.length) {
      curBlock.push(p);
    }
  }
  if (curBlock.length) blocks.push([curBlockPart, curBlock]);

  const part1 = [];
  const part2 = [];
  const part3 = [];
  const images = []; // { idCode, filename, ext, dataUrl, mime, blob, questionCode, location }

  const bindImages = (qCode, qImgs, solImgs, textFields, solText) => {
    let mainImgId = "";
    let fields = [...textFields];
    let sol = solText;
    qImgs.forEach((im, idx) => {
      const code = qImgs.length === 1 ? `${qCode}_DE` : `${qCode}_DE_${idx + 1}`;
      images.push({ idCode: code, filename: `${code}.${im.ext}`, ...im, questionCode: qCode, location: "DE" });
      if (idx === 0) {
        mainImgId = code;
        fields = fields.map((f) => f.split(im.token).join(""));
      } else {
        fields = fields.map((f) => f.split(im.token).join(`\n[[IMG: ${code}]]\n`));
      }
    });
    solImgs.forEach((im, idx) => {
      const code = solImgs.length === 1 ? `${qCode}_LG` : `${qCode}_LG_${idx + 1}`;
      images.push({ idCode: code, filename: `${code}.${im.ext}`, ...im, questionCode: qCode, location: "LG" });
      sol = sol.split(im.token).join(`[[IMG: ${code}]]\n`);
    });
    return { fields, sol, mainImgId };
  };

  for (const [partHint, rawParas] of blocks) {
    if (!rawParas.length) continue;
    const { qNum, para: firstClean } = stripQuestionPrefix(rawParas[0]);
    const { qParas, solParas } = splitQuestionAndSolution([firstClean, ...rawParas.slice(1)]);
    const mergedQ = mergeParagraphs(qParas);
    const mergedSol = mergeParagraphs(solParas);
    const m4 = extractOrderedMarkers(mergedQ, RE_OPT_4PA, ["A", "B", "C", "D"]);
    const mDS = extractOrderedMarkers(mergedQ, RE_OPT_DS, ["a", "b", "c", "d"]);

    let qType = 3;
    if (partHint === 1 && m4) qType = 1;
    else if (partHint === 2 && mDS) qType = 2;
    else if (partHint === 3) qType = 3;
    else if (m4) qType = 1;
    else if (mDS) qType = 2;

    if (qType === 1 && m4) {
      const maCau = `P1_C${part1.length + 1}`;
      const stem = mergedQ.text.slice(0, m4[0].start);
      const opts = m4.map((mk) => mergedQ.text.slice(mk.end, mk.cEnd));
      const ans = detect4PAAnswer(mergedQ, m4, mergedSol.text, qNum, answerTable);
      const { fields, sol, mainImgId } = bindImages(maCau, mergedQ.images, mergedSol.images, [stem, ...opts], mergedSol.text);
      part1.push({
        maCau,
        noiDung: normalizeTextWithLatex(fields[0]),
        choices: {
          A: normalizeTextWithLatex(fields[1]),
          B: normalizeTextWithLatex(fields[2]),
          C: normalizeTextWithLatex(fields[3]),
          D: normalizeTextWithLatex(fields[4]),
        },
        answer: ans,
        image: mainImgId,
        solution: normalizeTextWithLatex(sol),
      });
    } else if (qType === 2 && mDS) {
      const maCau = `P2_C${part2.length + 1}`;
      const stem = mergedQ.text.slice(0, mDS[0].start);
      const items = mDS.map((mk) => mergedQ.text.slice(mk.end, mk.cEnd));
      const [da, db, dc, dd] = detectDSAnswers(mergedQ, mDS, mergedSol.text);
      const { fields, sol, mainImgId } = bindImages(maCau, mergedQ.images, mergedSol.images, [stem, ...items], mergedSol.text);
      part2.push({
        maCau,
        noiDungChung: normalizeTextWithLatex(fields[0]),
        y: {
          a: normalizeTextWithLatex(fields[1]),
          b: normalizeTextWithLatex(fields[2]),
          c: normalizeTextWithLatex(fields[3]),
          d: normalizeTextWithLatex(fields[4]),
        },
        answers: { a: da, b: db, c: dc, d: dd },
        image: mainImgId,
        solution: normalizeTextWithLatex(sol),
      });
    } else {
      const maCau = `P3_C${part3.length + 1}`;
      const dapSo = detectShortAnswer(mergedQ, solParas, mergedSol.text);
      const stemClean = mergedQ.text.replace(RE_DAP_SO, "").trim();
      const { fields, sol, mainImgId } = bindImages(maCau, mergedQ.images, mergedSol.images, [stemClean], mergedSol.text);
      part3.push({
        maCau,
        noiDung: normalizeTextWithLatex(fields[0]),
        answer: dapSo,
        image: mainImgId,
        solution: normalizeTextWithLatex(sol),
      });
    }
  }

  stats.imageCount = images.length;
  return {
    title: fileName.replace(/\.docx$/i, ""),
    part1,
    part2,
    part3,
    images,
    stats,
  };
}

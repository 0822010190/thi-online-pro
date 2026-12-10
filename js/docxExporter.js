// ============================================================================
// XUẤT ĐỀ THI NGƯỢC RA FILE WORD (.DOCX) CHẠY 100% TRÊN TRÌNH DUYỆT (JSZIP)
// - Hỗ trợ công thức toán Word Equation gốc (OMML <m:oMath>) hoặc mã LaTeX ($...$)
// - Tự chuyển bảng \begin{array} thành bảng kẻ khung chuẩn Word (<w:tbl>)
// - Tự nhúng hình ảnh minh họa vào trong file .docx (tự đổi sang PNG nếu cần)
// - Hỗ trợ tùy chọn: Kèm đáp án & lời giải (cho GV) hoặc Bản đề trắng (in cho HS)
// ============================================================================

function xmlEsc(s) {
  return String(s || "")
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

// ============================================================================
// BỘ CHUYỂN ĐỔI LATEX -> WORD EQUATION (OMML <m:oMath>)
// ============================================================================
const LATEX_SYMBOLS = {
  // Quan hệ & phép toán
  "\\le": "≤", "\\leq": "≤", "\\leqslant": "≤",
  "\\ge": "≥", "\\geq": "≥", "\\geqslant": "≥",
  "\\ne": "≠", "\\neq": "≠",
  "\\approx": "≈", "\\sim": "∼", "\\equiv": "≡", "\\cong": "≅",
  "\\pm": "±", "\\mp": "∓",
  "\\times": "×", "\\cdot": "·", "\\div": "÷", "\\ast": "∗",
  "\\infty": "∞", "\\partial": "∂", "\\nabla": "∇",
  "\\in": "∈", "\\notin": "∉", "\\subset": "⊂", "\\subseteq": "⊆",
  "\\supset": "⊃", "\\supseteq": "⊇", "\\cup": "∪", "\\cap": "∩", "\\emptyset": "∅", "\\varnothing": "∅",
  "\\forall": "∀", "\\exists": "∃", "\\neg": "¬", "\\wedge": "∧", "\\vee": "∨",
  "\\Rightarrow": "⇒", "\\Leftarrow": "⇐", "\\Leftrightarrow": "⇔",
  "\\rightarrow": "→", "\\to": "→", "\\leftarrow": "←", "\\leftrightarrow": "↔", "\\mapsto": "↦",
  "\\perp": "⊥", "\\parallel": "∥", "\\angle": "∠", "\\triangle": "△", "\\square": "□",
  "\\circ": "°", "\\degree": "°", "\\prime": "′",
  "\\ldots": "…", "\\cdots": "⋯", "\\dots": "…",
  "\\sum": "∑", "\\prod": "∏", "\\int": "∫",
  // Tập số
  "\\mathbb{R}": "ℝ", "\\mathbb{N}": "ℕ", "\\mathbb{Z}": "ℤ", "\\mathbb{Q}": "ℚ", "\\mathbb{C}": "ℂ",
  // Hy Lạp
  "\\alpha": "α", "\\beta": "β", "\\gamma": "γ", "\\delta": "δ", "\\epsilon": "ε", "\\varepsilon": "ε",
  "\\zeta": "ζ", "\\eta": "η", "\\theta": "θ", "\\vartheta": "ϑ", "\\iota": "ι", "\\kappa": "κ",
  "\\lambda": "λ", "\\mu": "μ", "\\nu": "ν", "\\xi": "ξ", "\\pi": "π", "\\rho": "ρ",
  "\\sigma": "σ", "\\tau": "τ", "\\upsilon": "υ", "\\phi": "φ", "\\varphi": "φ", "\\chi": "χ",
  "\\psi": "ψ", "\\omega": "ω",
  "\\Gamma": "Γ", "\\Delta": "Δ", "\\Theta": "Θ", "\\Lambda": "Λ", "\\Xi": "Ξ",
  "\\Pi": "Π", "\\Sigma": "Σ", "\\Phi": "Φ", "\\Psi": "Ψ", "\\Omega": "Ω",
  // Ký hiệu escape
  "\\%": "%", "\\{": "{", "\\}": "}", "\\_": "_", "\\$": "$", "\\&": "&", "\\#": "#", "\\\\": " ",
  "\\,": " ", "\\;": " ", "\\:": " ", "\\!": "", "\\quad": "  ", "\\qquad": "    ", "\\ ": " ",
};

const LATEX_FUNCS = new Set([
  "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
  "ln", "log", "lg", "exp", "lim", "min", "max", "sup", "inf", "det", "gcd", "mod",
]);

function ommlRun(text, isNormalText = false) {
  const safe = xmlEsc(text);
  if (!safe) return "";
  const rPr = isNormalText
    ? `<m:rPr><m:nor/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>`
    : `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>`;
  return `<m:r>${rPr}<m:t xml:space="preserve">${safe}</m:t></m:r>`;
}

function ensureNonEmptyOmml(inner) {
  return inner && inner.trim() ? inner : ommlRun(" ", true);
}

function readBalancedGroup(str, pos) {
  while (pos < str.length && /\s/.test(str[pos])) pos++;
  if (pos >= str.length) return { content: "", next: pos };
  if (str[pos] === "{") {
    let depth = 1;
    let i = pos + 1;
    while (i < str.length && depth > 0) {
      if (str[i] === "\\" && i + 1 < str.length) {
        i += 2;
        continue;
      }
      if (str[i] === "{") depth++;
      else if (str[i] === "}") depth--;
      i++;
    }
    return { content: str.slice(pos + 1, Math.max(pos + 1, i - 1)), next: i };
  }
  if (str[pos] === "\\") {
    const m = str.slice(pos).match(/^\\(?:[a-zA-Z]+|.)/);
    if (m) return { content: m[0], next: pos + m[0].length };
  }
  return { content: str[pos], next: pos + 1 };
}

function readBracketGroup(str, pos) {
  while (pos < str.length && /\s/.test(str[pos])) pos++;
  if (str[pos] !== "[") return null;
  let depth = 1;
  let i = pos + 1;
  while (i < str.length && depth > 0) {
    if (str[i] === "[") depth++;
    else if (str[i] === "]") depth--;
    i++;
  }
  return { content: str.slice(pos + 1, Math.max(pos + 1, i - 1)), next: i };
}

function findMatchingRightDelim(str, startPos) {
  let depth = 1;
  let i = startPos;
  while (i < str.length) {
    if (str.startsWith("\\left", i)) {
      depth++;
      i += 5;
      continue;
    }
    if (str.startsWith("\\right", i)) {
      depth--;
      if (depth === 0) {
        let j = i + 6;
        while (j < str.length && /\s/.test(str[j])) j++;
        let endDelim = "";
        if (str[j] === "\\") {
          const m = str.slice(j).match(/^\\(?:[a-zA-Z]+|.)/);
          if (m) { endDelim = m[0]; j += m[0].length; }
        } else if (j < str.length) {
          endDelim = str[j]; j++;
        }
        return { inner: str.slice(startPos, i), endDelim, next: j };
      }
      i += 6;
      continue;
    }
    i++;
  }
  return null;
}

function mapDelimChar(d) {
  if (!d || d === ".") return "";
  if (d === "\\{" || d === "{") return "{";
  if (d === "\\}" || d === "}") return "}";
  if (d === "\\|" || d === "\\Vert") return "‖";
  if (d === "\\vert") return "|";
  if (d === "\\langle") return "⟨";
  if (d === "\\rangle") return "⟩";
  return d;
}

function parseLatexExprToOmml(src) {
  const atoms = [];
  let i = 0;

  while (i < src.length) {
    const ch = src[i];

    // Bỏ qua khoảng trắng thừa
    if (/\s/.test(ch)) {
      i++;
      continue;
    }

    // Xử lý chỉ số trên / dưới gắn vào atom ngay trước nó
    if (ch === "^" || ch === "_") {
      const base = atoms.length ? atoms.pop() : ommlRun(" ", true);
      let sup = null;
      let sub = null;
      while (i < src.length && (src[i] === "^" || src[i] === "_")) {
        const op = src[i++];
        const grp = readBalancedGroup(src, i);
        i = grp.next;
        const parsed = ensureNonEmptyOmml(parseLatexExprToOmml(grp.content));
        if (op === "^") sup = parsed;
        else sub = parsed;
        while (i < src.length && /\s/.test(src[i])) i++;
      }
      if (sup && sub) {
        atoms.push(`<m:sSubSup><m:e>${ensureNonEmptyOmml(base)}</m:e><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup></m:sSubSup>`);
      } else if (sup) {
        atoms.push(`<m:sSup><m:e>${ensureNonEmptyOmml(base)}</m:e><m:sup>${sup}</m:sup></m:sSup>`);
      } else if (sub) {
        atoms.push(`<m:sSub><m:e>${ensureNonEmptyOmml(base)}</m:e><m:sub>${sub}</m:sub></m:sSub>`);
      }
      continue;
    }

    // Nhóm { ... }
    if (ch === "{") {
      const grp = readBalancedGroup(src, i);
      i = grp.next;
      atoms.push(parseLatexExprToOmml(grp.content));
      continue;
    }

    // Lệnh \...
    if (ch === "\\") {
      // \begin{cases} ... \end{cases}
      if (src.startsWith("\\begin{cases}", i)) {
        const endIdx = src.indexOf("\\end{cases}", i);
        if (endIdx !== -1) {
          const body = src.slice(i + 13, endIdx);
          i = endIdx + 11;
          const rows = body.split(/\\\\/).map((r) => r.replace(/&/g, " ").trim()).filter(Boolean);
          const mrXml = (rows.length ? rows : [""])
            .map((r) => `<m:mr><m:e>${ensureNonEmptyOmml(parseLatexExprToOmml(r))}</m:e></m:mr>`)
            .join("");
          atoms.push(`<m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr><m:e><m:m>${mrXml}</m:m></m:e></m:d>`);
          continue;
        }
      }

      // \left ... \right
      if (src.startsWith("\\left", i)) {
        let j = i + 5;
        while (j < src.length && /\s/.test(src[j])) j++;
        let begDelim = "";
        if (src[j] === "\\") {
          const dm = src.slice(j).match(/^\\(?:[a-zA-Z]+|.)/);
          if (dm) { begDelim = dm[0]; j += dm[0].length; }
        } else if (j < src.length) {
          begDelim = src[j]; j++;
        }
        const matched = findMatchingRightDelim(src, j);
        if (matched) {
          i = matched.next;
          const bChr = xmlEsc(mapDelimChar(begDelim));
          const eChr = xmlEsc(mapDelimChar(matched.endDelim));
          atoms.push(
            `<m:d><m:dPr><m:begChr m:val="${bChr}"/><m:endChr m:val="${eChr}"/></m:dPr><m:e>${ensureNonEmptyOmml(parseLatexExprToOmml(matched.inner))}</m:e></m:d>`
          );
          continue;
        }
      }

      // Đọc tên lệnh
      const cmdMatch = src.slice(i).match(/^\\(?:[a-zA-Z]+|.)/);
      const cmd = cmdMatch ? cmdMatch[0] : "\\";
      i += cmd.length;

      if (cmd === "\\frac" || cmd === "\\dfrac" || cmd === "\\tfrac") {
        const gNum = readBalancedGroup(src, i); i = gNum.next;
        const gDen = readBalancedGroup(src, i); i = gDen.next;
        atoms.push(
          `<m:f><m:num>${ensureNonEmptyOmml(parseLatexExprToOmml(gNum.content))}</m:num><m:den>${ensureNonEmptyOmml(parseLatexExprToOmml(gDen.content))}</m:den></m:f>`
        );
        continue;
      }

      if (cmd === "\\sqrt") {
        const opt = readBracketGroup(src, i);
        if (opt) i = opt.next;
        const gRad = readBalancedGroup(src, i); i = gRad.next;
        const inner = ensureNonEmptyOmml(parseLatexExprToOmml(gRad.content));
        if (opt && opt.content.trim()) {
          atoms.push(`<m:rad><m:deg>${ensureNonEmptyOmml(parseLatexExprToOmml(opt.content))}</m:deg><m:e>${inner}</m:e></m:rad>`);
        } else {
          atoms.push(`<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${inner}</m:e></m:rad>`);
        }
        continue;
      }

      if (cmd === "\\overline" || cmd === "\\bar") {
        const g = readBalancedGroup(src, i); i = g.next;
        atoms.push(`<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${ensureNonEmptyOmml(parseLatexExprToOmml(g.content))}</m:e></m:bar>`);
        continue;
      }

      if (cmd === "\\widehat" || cmd === "\\hat" || cmd === "\\vec" || cmd === "\\overrightarrow" || cmd === "\\tilde") {
        const g = readBalancedGroup(src, i); i = g.next;
        const accChar = cmd.includes("vec") ? "\u20D7" : cmd === "\\tilde" ? "\u0303" : "\u0302";
        atoms.push(`<m:acc><m:accPr><m:chr m:val="${accChar}"/></m:accPr><m:e>${ensureNonEmptyOmml(parseLatexExprToOmml(g.content))}</m:e></m:acc>`);
        continue;
      }

      if (cmd === "\\text" || cmd === "\\mathrm" || cmd === "\\textbf" || cmd === "\\mbox") {
        const g = readBalancedGroup(src, i); i = g.next;
        if (g.content) atoms.push(ommlRun(g.content, true));
        continue;
      }

      if (cmd === "\\mathbb") {
        const g = readBalancedGroup(src, i); i = g.next;
        const sym = LATEX_SYMBOLS[`\\mathbb{${g.content.trim()}}`] || g.content;
        atoms.push(ommlRun(sym, true));
        continue;
      }

      if (cmd === "\\displaystyle" || cmd === "\\limits" || cmd === "\\nolimits" || cmd === "\\big" || cmd === "\\Big" || cmd === "\\bigg" || cmd === "\\Bigg") {
        continue;
      }

      const bare = cmd.slice(1);
      if (LATEX_FUNCS.has(bare)) {
        let peek = i;
        while (peek < src.length && /\s/.test(src[peek])) peek++;
        const attachScript = src[peek] === "_" || src[peek] === "^";
        atoms.push(ommlRun(attachScript ? bare : bare + " ", true));
        continue;
      }

      if (LATEX_SYMBOLS[cmd] !== undefined) {
        if (LATEX_SYMBOLS[cmd]) atoms.push(ommlRun(LATEX_SYMBOLS[cmd], false));
        continue;
      }

      // Fallback an toàn cho lệnh lạ
      atoms.push(ommlRun(bare, true));
      continue;
    }

    // Ký tự thường / số / biến / dấu toán
    const plainMatch = src.slice(i).match(/^[A-Za-z0-9.,;:!?'+\-*/=()[\]|<>]+/);
    if (plainMatch) {
      let tok = plainMatch[0];
      i += tok.length;
      // Nếu ngay sau chuỗi dài là ^ hoặc _, chỉ tách ký tự cuối làm cơ số
      if ((src[i] === "^" || src[i] === "_") && tok.length > 1) {
        atoms.push(ommlRun(tok.slice(0, -1), false));
        atoms.push(ommlRun(tok.slice(-1), false));
      } else {
        atoms.push(ommlRun(tok, false));
      }
      continue;
    }

    // Ký tự Unicode khác (tiếng Việt trong công thức...)
    atoms.push(ommlRun(ch, true));
    i++;
  }

  return atoms.join("");
}

function latexToOmmlInline(latex) {
  const body = parseLatexExprToOmml(String(latex || "").trim());
  return `<m:oMath>${ensureNonEmptyOmml(body)}</m:oMath>`;
}

// ============================================================================
// TÁCH BẢNG \begin{array} & RENDER ĐOẠN VĂN BẢN WORD (<w:p> / <w:tbl>)
// ============================================================================
function buildTextRun(text, opts = {}) {
  if (!text) return "";
  const rPrParts = [
    `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>`,
    `<w:sz w:val="${opts.sizeHalfPt || 26}"/>`,
    `<w:szCs w:val="${opts.sizeHalfPt || 26}"/>`,
  ];
  if (opts.bold) rPrParts.push(`<w:b/>`);
  if (opts.italic) rPrParts.push(`<w:i/>`);
  if (opts.underline) rPrParts.push(`<w:u w:val="single"/>`);
  if (opts.color) rPrParts.push(`<w:color w:val="${opts.color}"/>`);
  return `<w:r><w:rPr>${rPrParts.join("")}</w:rPr><w:t xml:space="preserve">${xmlEsc(text)}</w:t></w:r>`;
}

function renderInlineContentToRuns(text, { useOmml = true, runOpts = {} } = {}) {
  const s = String(text || "");
  if (!s) return "";
  if (!useOmml) return buildTextRun(s, runOpts);

  // Tách các đoạn $$...$$ hoặc $...$
  const parts = [];
  const re = /\$\$([\s\S]+?)\$\$|\$([^$\n]+?)\$/g;
  let last = 0;
  let m;
  while ((m = re.exec(s)) !== null) {
    if (m.index > last) {
      parts.push(buildTextRun(s.slice(last, m.index), runOpts));
    }
    const latex = (m[1] ?? m[2] ?? "").trim();
    if (latex) {
      parts.push(latexToOmmlInline(latex));
    }
    last = re.lastIndex;
  }
  if (last < s.length) {
    parts.push(buildTextRun(s.slice(last), runOpts));
  }
  return parts.join("");
}

function buildParagraph(innerXml, { align = "", spaceBefore = 0, spaceAfter = 80, indentLeft = 0, shadeFill = "" } = {}) {
  const pPr = [];
  if (align) pPr.push(`<w:jc w:val="${align}"/>`);
  pPr.push(`<w:spacing w:before="${spaceBefore}" w:after="${spaceAfter}" w:line="276" w:lineRule="auto"/>`);
  if (indentLeft) pPr.push(`<w:ind w:left="${indentLeft}"/>`);
  if (shadeFill) pPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${shadeFill}"/>`);
  const pPrXml = pPr.length ? `<w:pPr>${pPr.join("")}</w:pPr>` : "";
  return `<w:p>${pPrXml}${innerXml}</w:p>`;
}

function parseArrayTableBlock(arrayBody, useOmml) {
  const rawRows = arrayBody
    .replace(/\\hline/g, "")
    .split(/\\\\/)
    .map((r) => r.trim())
    .filter(Boolean);

  if (!rawRows.length) return "";

  let maxCols = 1;
  const parsedRows = rawRows.map((rowStr) => {
    const cells = rowStr.split("&").map((c) => {
      const trimmed = c.trim();
      const mc = trimmed.match(/^\\multicolumn\{(\d+)\}\{[^}]*\}\{([\s\S]*)\}$/);
      if (mc) {
        return { span: Math.max(1, parseInt(mc[1], 10) || 1), content: mc[2].trim() };
      }
      return { span: 1, content: trimmed };
    });
    const colSum = cells.reduce((s, x) => s + x.span, 0);
    if (colSum > maxCols) maxCols = colSum;
    return cells;
  });

  const colW = Math.max(900, Math.floor(9400 / maxCols));
  const tblGridXml = `<w:tblGrid>${Array.from({ length: maxCols }, () => `<w:gridCol w:w="${colW}"/>`).join("")}</w:tblGrid>`;

  const rowsXml = parsedRows.map((cells, rIdx) => {
    const tcs = cells.map(({ span, content }) => {
      // Xử lý \text{...} trong ô bảng
      let cellInnerXml = "";
      if (/^\\text\{([\s\S]*)\}$/.test(content)) {
        const plain = content.replace(/^\\text\{([\s\S]*)\}$/, "$1").replace(/\\%/g, "%");
        cellInnerXml = buildTextRun(plain, { bold: rIdx === 0, sizeHalfPt: 24 });
      } else if (/\\text\{/.test(content)) {
        // Ô pha lẫn \text{...} và toán
        const pieces = [];
        let idx = 0;
        const tre = /\\text\{([^}]*)\}/g;
        let tm;
        while ((tm = tre.exec(content)) !== null) {
          const before = content.slice(idx, tm.index).trim();
          if (before) pieces.push(useOmml ? latexToOmmlInline(before) : buildTextRun(`$${before}$`, { sizeHalfPt: 24 }));
          pieces.push(buildTextRun(tm[1].replace(/\\%/g, "%"), { bold: rIdx === 0, sizeHalfPt: 24 }));
          idx = tre.lastIndex;
        }
        const tail = content.slice(idx).trim();
        if (tail) pieces.push(useOmml ? latexToOmmlInline(tail) : buildTextRun(`$${tail}$`, { sizeHalfPt: 24 }));
        cellInnerXml = pieces.join("");
      } else if (/\\[a-zA-Z]+|[\^_]/.test(content)) {
        cellInnerXml = useOmml ? latexToOmmlInline(content) : buildTextRun(`$${content}$`, { sizeHalfPt: 24 });
      } else {
        cellInnerXml = buildTextRun(content.replace(/\\%/g, "%"), { bold: rIdx === 0, sizeHalfPt: 24 });
      }

      const spanXml = span > 1 ? `<w:gridSpan w:val="${span}"/>` : "";
      const shdXml = rIdx === 0 ? `<w:shd w:val="clear" w:color="auto" w:fill="EEF2FF"/>` : "";
      return `
        <w:tc>
          <w:tcPr>
            <w:tcW w:w="${colW * span}" w:type="dxa"/>
            ${spanXml}
            ${shdXml}
            <w:tcMar><w:top w:w="60" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar>
            <w:vAlign w:val="center"/>
          </w:tcPr>
          ${buildParagraph(cellInnerXml, { align: "center", spaceAfter: 0 })}
        </w:tc>
      `;
    }).join("");
    return `<w:tr>${tcs}</w:tr>`;
  }).join("");

  return `
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="${colW * maxCols}" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:space="0" w:color="334155"/>
          <w:left w:val="single" w:sz="6" w:space="0" w:color="334155"/>
          <w:bottom w:val="single" w:sz="6" w:space="0" w:color="334155"/>
          <w:right w:val="single" w:sz="6" w:space="0" w:color="334155"/>
          <w:insideH w:val="single" w:sz="4" w:space="0" w:color="64748B"/>
          <w:insideV w:val="single" w:sz="4" w:space="0" w:color="64748B"/>
        </w:tblBorders>
      </w:tblPr>
      ${tblGridXml}
      ${rowsXml}
    </w:tbl>
  `;
}

// Chuyển một đoạn văn bản có thể chứa xuống dòng (\n) & bảng \begin{array} thành chuỗi XML (<w:p> và <w:tbl>)
function renderRichTextBlocks(text, { prefixXml = "", useOmml = true, runOpts = {}, paraOpts = {} } = {}) {
  const s = String(text || "").replace(/\r\n/g, "\n");
  // Tìm khối $\begin{array}{...}...\end{array}$ hoặc $$\begin{array}{...}...\end{array}$$
  const arrRe = /\${1,2}\s*\\begin\{array\}\{[^}]*\}([\s\S]*?)\\end\{array\}\s*\${1,2}/g;
  const segments = [];
  let last = 0;
  let m;
  while ((m = arrRe.exec(s)) !== null) {
    if (m.index > last) segments.push({ type: "text", val: s.slice(last, m.index) });
    segments.push({ type: "table", val: m[1] });
    last = arrRe.lastIndex;
  }
  if (last < s.length) segments.push({ type: "text", val: s.slice(last) });
  if (!segments.length) segments.push({ type: "text", val: "" });

  const out = [];
  let usedPrefix = false;

  for (const seg of segments) {
    if (seg.type === "table") {
      if (!usedPrefix && prefixXml) {
        out.push(buildParagraph(prefixXml, paraOpts));
        usedPrefix = true;
      }
      out.push(parseArrayTableBlock(seg.val, useOmml));
    } else {
      const lines = seg.val.split("\n");
      for (const ln of lines) {
        const trimmed = ln.trim();
        if (!trimmed && usedPrefix) continue;
        const pre = !usedPrefix ? prefixXml : "";
        usedPrefix = true;
        out.push(buildParagraph(pre + renderInlineContentToRuns(trimmed, { useOmml, runOpts }), paraOpts));
      }
    }
  }
  return out.join("");
}

// ============================================================================
// TẢI & NHÚNG ẢNH PNG VÀO FILE .DOCX
// ============================================================================
async function loadImageAsPngBytes(url) {
  if (!url) return null;
  try {
    let blob;
    if (url.startsWith("data:")) {
      const res = await fetch(url);
      blob = await res.blob();
    } else {
      const res = await fetch(url, { mode: "cors" });
      if (!res.ok) return null;
      blob = await res.blob();
    }

    // Dùng Image + Canvas để luôn lấy đúng kích thước thật & chuyển sang PNG chuẩn Word
    const objUrl = URL.createObjectURL(blob);
    try {
      const img = await new Promise((resolve, reject) => {
        const el = new Image();
        el.crossOrigin = "anonymous";
        el.onload = () => resolve(el);
        el.onerror = reject;
        el.src = objUrl;
      });
      const w = img.naturalWidth || 400;
      const h = img.naturalHeight || 260;

      // Nếu đã là PNG hoặc JPEG hợp lệ, giữ nguyên bytes gốc để khỏi mờ; nếu webp/svg đổi sang PNG
      if (blob.type === "image/png" || blob.type === "image/jpeg") {
        const buf = await blob.arrayBuffer();
        return {
          bytes: new Uint8Array(buf),
          ext: blob.type === "image/jpeg" ? "jpg" : "png",
          widthPx: w,
          heightPx: h,
        };
      }

      const canvas = document.createElement("canvas");
      canvas.width = w;
      canvas.height = h;
      canvas.getContext("2d").drawImage(img, 0, 0);
      const pngBlob = await new Promise((resolve) => canvas.toBlob(resolve, "image/png"));
      const buf = await pngBlob.arrayBuffer();
      return { bytes: new Uint8Array(buf), ext: "png", widthPx: w, heightPx: h };
    } finally {
      URL.revokeObjectURL(objUrl);
    }
  } catch {
    return null;
  }
}

function buildDrawingParagraph(rId, docPrId, widthPx, heightPx) {
  const MAX_W_EMU = 4600000; // ~12.7 cm
  const MAX_H_EMU = 3000000; // ~8.3 cm
  let cx = Math.round((widthPx || 360) * 9525);
  let cy = Math.round((heightPx || 240) * 9525);
  if (cx > MAX_W_EMU) {
    const scale = MAX_W_EMU / cx;
    cx = MAX_W_EMU;
    cy = Math.round(cy * scale);
  }
  if (cy > MAX_H_EMU) {
    const scale = MAX_H_EMU / cy;
    cy = MAX_H_EMU;
    cx = Math.round(cx * scale);
  }
  cx = Math.max(cx, 300000);
  cy = Math.max(cy, 200000);

  return `
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:before="60" w:after="100"/></w:pPr>
      <w:r>
        <w:drawing>
          <wp:inline distT="0" distB="0" distL="0" distR="0">
            <wp:extent cx="${cx}" cy="${cy}"/>
            <wp:docPr id="${docPrId}" name="Picture ${docPrId}"/>
            <wp:cNvGraphicFramePr>
              <a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>
            </wp:cNvGraphicFramePr>
            <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                  <pic:nvPicPr>
                    <pic:cNvPr id="${docPrId}" name="image_${docPrId}"/>
                    <pic:cNvPicPr/>
                  </pic:nvPicPr>
                  <pic:blipFill>
                    <a:blip r:embed="${rId}"/>
                    <a:stretch><a:fillRect/></a:stretch>
                  </pic:blipFill>
                  <pic:spPr>
                    <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                  </pic:spPr>
                </pic:pic>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
  `;
}

// ============================================================================
// HÀM CHÍNH: XUẤT ĐỀ THI RA FILE WORD (.DOCX) VÀ TẢI VỀ MÁY
// ============================================================================
export async function exportExamToDocx(exam, {
  includeAnswers = true,
  includeSolutions = true,
  mathMode = "omml", // "omml" (Word Equation gốc) | "latex" (giữ $...$)
} = {}) {
  if (!window.JSZip) throw new Error("Thiếu thư viện JSZip để tạo file Word.");
  const useOmml = mathMode === "omml";
  const q = exam.questions || { part1: [], part2: [], part3: [] };
  const imgMap = exam.image_urls || {};
  const st = exam.settings || {};

  const zip = new window.JSZip();
  const mediaFiles = []; // { rId, filename, bytes, widthPx, heightPx }
  const codeToMedia = new Map();
  let nextRelId = 10;
  let nextDocPrId = 1;

  // 1. Tải trước toàn bộ ảnh được dùng trong đề
  const usedImgCodes = new Set();
  [...(q.part1 || []), ...(q.part2 || []), ...(q.part3 || [])].forEach((item) => {
    if (item.image && imgMap[item.image]) usedImgCodes.add(item.image);
  });

  for (const code of usedImgCodes) {
    const loaded = await loadImageAsPngBytes(imgMap[code]);
    if (loaded) {
      const rId = `rId${nextRelId++}`;
      const filename = `image_${mediaFiles.length + 1}.${loaded.ext}`;
      const rec = { rId, filename, ...loaded };
      mediaFiles.push(rec);
      codeToMedia.set(code, rec);
      zip.file(`word/media/${filename}`, loaded.bytes);
    }
  }

  function renderQuestionImage(code) {
    if (!code || !codeToMedia.has(code)) return "";
    const rec = codeToMedia.get(code);
    return buildDrawingParagraph(rec.rId, nextDocPrId++, rec.widthPx, rec.heightPx);
  }

  const bodyBlocks = [];

  // Tiêu đề đề thi
  bodyBlocks.push(buildParagraph(
    buildTextRun(String(exam.title || "ĐỀ KIỂM TRA TRẮC NGHIỆM").toUpperCase(), { bold: true, sizeHalfPt: 32, color: "1E3A8A" }),
    { align: "center", spaceAfter: 60 }
  ));

  const subMeta = [
    exam.teacher_name ? exam.teacher_name : "",
    exam.owner_email ? `(${exam.owner_email})` : "",
    `Thời gian làm bài: ${st.timeLimitMin || 90} phút`,
    includeAnswers ? "Bản giáo viên (có đáp án)" : "Bản in học sinh",
  ].filter(Boolean).join("  •  ");
  bodyBlocks.push(buildParagraph(
    buildTextRun(subMeta, { italic: true, sizeHalfPt: 22, color: "475569" }),
    { align: "center", spaceAfter: 200 }
  ));

  // ==================== PHẦN I: TRẮC NGHIỆM 4 PHƯƠNG ÁN ====================
  if ((q.part1 || []).length) {
    bodyBlocks.push(buildParagraph(
      buildTextRun("PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn.", { bold: true, sizeHalfPt: 26, color: "0F172A" }),
      { spaceBefore: 140, spaceAfter: 100 }
    ));

    (q.part1 || []).forEach((item, idx) => {
      const prefix = buildTextRun(`Câu ${idx + 1}. `, { bold: true, color: "1D4ED8" });
      bodyBlocks.push(renderRichTextBlocks(item.noiDung || "", { prefixXml: prefix, useOmml, paraOpts: { spaceAfter: 60 } }));
      if (item.image) bodyBlocks.push(renderQuestionImage(item.image));

      // Xuất 4 phương án A, B, C, D (nếu kèm đáp án thì gạch chân + tô đỏ đậm chữ cái đúng chuẩn Word!)
      ["A", "B", "C", "D"].forEach((k) => {
        const isCorrect = includeAnswers && item.answer === k;
        const labelXml = buildTextRun(`${k}. `, {
          bold: true,
          underline: isCorrect,
          color: isCorrect ? "DC2626" : "0F172A",
        });
        const choiceTxt = (item.choices || {})[k] || "";
        bodyBlocks.push(buildParagraph(
          labelXml + renderInlineContentToRuns(choiceTxt, {
            useOmml,
            runOpts: isCorrect ? { bold: true, color: "DC2626" } : {},
          }),
          { indentLeft: 360, spaceAfter: 40 }
        ));
      });

      if (includeSolutions && item.solution) {
        const solPre = buildTextRun("Lời giải: ", { bold: true, italic: true, color: "047857" });
        bodyBlocks.push(renderRichTextBlocks(item.solution, {
          prefixXml: solPre,
          useOmml,
          paraOpts: { indentLeft: 360, spaceAfter: 80, shadeFill: "F0FDF4" },
        }));
      }
    });
  }

  // ==================== PHẦN II: TRẮC NGHIỆM ĐÚNG / SAI ====================
  if ((q.part2 || []).length) {
    bodyBlocks.push(buildParagraph(
      buildTextRun("PHẦN II. Câu trắc nghiệm đúng sai.", { bold: true, sizeHalfPt: 26, color: "0F172A" }),
      { spaceBefore: 200, spaceAfter: 100 }
    ));

    (q.part2 || []).forEach((item, idx) => {
      const prefix = buildTextRun(`Câu ${idx + 1}. `, { bold: true, color: "1D4ED8" });
      bodyBlocks.push(renderRichTextBlocks(item.noiDungChung || "", { prefixXml: prefix, useOmml, paraOpts: { spaceAfter: 60 } }));
      if (item.image) bodyBlocks.push(renderQuestionImage(item.image));

      const ans = item.answers || {};
      ["a", "b", "c", "d"].forEach((k) => {
        const isTrue = includeAnswers && ans[k] === "Đ";
        const isFalse = includeAnswers && ans[k] === "S";
        const tag = includeAnswers && ans[k] ? ` [${ans[k] === "Đ" ? "Đúng" : "Sai"}]` : "";
        const labelXml = buildTextRun(`${k}) `, {
          bold: true,
          underline: isTrue,
          color: isTrue ? "047857" : isFalse ? "DC2626" : "0F172A",
        });
        const tagXml = tag ? buildTextRun(tag, { bold: true, color: isTrue ? "047857" : "DC2626" }) : "";
        bodyBlocks.push(buildParagraph(
          labelXml + renderInlineContentToRuns((item.y || {})[k] || "", { useOmml }) + tagXml,
          { indentLeft: 360, spaceAfter: 40 }
        ));
      });

      if (includeSolutions && item.solution) {
        const solPre = buildTextRun("Lời giải: ", { bold: true, italic: true, color: "047857" });
        bodyBlocks.push(renderRichTextBlocks(item.solution, {
          prefixXml: solPre,
          useOmml,
          paraOpts: { indentLeft: 360, spaceAfter: 80, shadeFill: "F0FDF4" },
        }));
      }
    });
  }

  // ==================== PHẦN III: TRẢ LỜI NGẮN ====================
  if ((q.part3 || []).length) {
    bodyBlocks.push(buildParagraph(
      buildTextRun("PHẦN III. Câu trắc nghiệm trả lời ngắn.", { bold: true, sizeHalfPt: 26, color: "0F172A" }),
      { spaceBefore: 200, spaceAfter: 100 }
    ));

    (q.part3 || []).forEach((item, idx) => {
      const prefix = buildTextRun(`Câu ${idx + 1}. `, { bold: true, color: "1D4ED8" });
      bodyBlocks.push(renderRichTextBlocks(item.noiDung || "", { prefixXml: prefix, useOmml, paraOpts: { spaceAfter: 60 } }));
      if (item.image) bodyBlocks.push(renderQuestionImage(item.image));

      if (includeAnswers && item.answer) {
        bodyBlocks.push(buildParagraph(
          buildTextRun("Đáp số: ", { bold: true, color: "DC2626" }) + buildTextRun(String(item.answer), { bold: true, color: "DC2626" }),
          { indentLeft: 360, spaceAfter: 60 }
        ));
      }

      if (includeSolutions && item.solution) {
        const solPre = buildTextRun("Lời giải: ", { bold: true, italic: true, color: "047857" });
        bodyBlocks.push(renderRichTextBlocks(item.solution, {
          prefixXml: solPre,
          useOmml,
          paraOpts: { indentLeft: 360, spaceAfter: 80, shadeFill: "F0FDF4" },
        }));
      }
    });
  }

  // ==================== BẢNG ĐÁP ÁN TỔNG HỢP CUỐI ĐỀ ====================
  if (includeAnswers) {
    bodyBlocks.push(buildParagraph(
      buildTextRun("BẢNG ĐÁP ÁN TỔNG HỢP", { bold: true, sizeHalfPt: 26, color: "1E3A8A" }),
      { align: "center", spaceBefore: 260, spaceAfter: 80 }
    ));

    if ((q.part1 || []).length) {
      const line1 = (q.part1 || []).map((x, i) => `${i + 1}${x.answer || "?"}`).join("  |  ");
      bodyBlocks.push(buildParagraph(
        buildTextRun("Phần I: ", { bold: true }) + buildTextRun(line1),
        { spaceAfter: 60 }
      ));
    }
    if ((q.part2 || []).length) {
      const line2 = (q.part2 || []).map((x, i) => {
        const a = x.answers || {};
        return `Câu ${i + 1}: ${a.a || "?"}${a.b || "?"}${a.c || "?"}${a.d || "?"}`;
      }).join("  |  ");
      bodyBlocks.push(buildParagraph(
        buildTextRun("Phần II: ", { bold: true }) + buildTextRun(line2),
        { spaceAfter: 60 }
      ));
    }
    if ((q.part3 || []).length) {
      const line3 = (q.part3 || []).map((x, i) => `Câu ${i + 1}: ${x.answer || "?"}`).join("  |  ");
      bodyBlocks.push(buildParagraph(
        buildTextRun("Phần III: ", { bold: true }) + buildTextRun(line3),
        { spaceAfter: 60 }
      ));
    }
  }

  // 2. Tạo các file XML chuẩn OOXML
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
  xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <w:body>
    ${bodyBlocks.join("\n")}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>
        <w:sz w:val="26"/>
        <w:szCs w:val="26"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr>
      <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>
      <w:sz w:val="26"/>
      <w:szCs w:val="26"/>
    </w:rPr>
  </w:style>
</w:styles>`;

  const docRelsItems = [
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
    ...mediaFiles.map(
      (m) => `<Relationship Id="${m.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.filename}"/>`
    ),
  ].join("\n  ");

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${docRelsItems}
</Relationships>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

  zip.file("[Content_Types].xml", contentTypesXml);
  zip.file("_rels/.rels", rootRelsXml);
  zip.file("word/document.xml", documentXml);
  zip.file("word/styles.xml", stylesXml);
  zip.file("word/_rels/document.xml.rels", docRelsXml);

  const blob = await zip.generateAsync({
    type: "blob",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });

  const safeName = String(exam.title || exam.slug || "De_Thi")
    .replace(/[\\/:*?"<>|]+/g, "_")
    .replace(/\s+/g, "_")
    .slice(0, 60);
  const suffix = includeAnswers ? "_CoDapAn" : "_DeTrang";
  const a = document.createElement("a");
  const dlUrl = URL.createObjectURL(blob);
  a.href = dlUrl;
  a.download = `${safeName}${suffix}.docx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(dlUrl), 3000);
}

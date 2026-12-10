// Chuyển đổi trực tiếp Word Equation (OMML <m:oMath>) sang LaTeX ngay trên trình duyệt
import { sanitizeMathBody } from "./latexNormalizer.js";

const SYMBOL_MAP = {
  "≠": "\\ne ", "≤": "\\le ", "≥": "\\ge ", "±": "\\pm ", "∓": "\\mp ",
  "×": "\\times ", "÷": "\\div ", "·": "\\cdot ", "∙": "\\cdot ", "∞": "\\infty ",
  "⇒": "\\Rightarrow ", "⇔": "\\Leftrightarrow ", "→": "\\to ", "←": "\\leftarrow ",
  "↦": "\\mapsto ", "∈": "\\in ", "∉": "\\notin ", "⊂": "\\subset ", "⊆": "\\subseteq ",
  "⊃": "\\supset ", "⊇": "\\supseteq ", "∪": "\\cup ", "∩": "\\cap ", "∅": "\\emptyset ",
  "∀": "\\forall ", "∃": "\\exists ", "⊥": "\\perp ", "∥": "\\parallel ", "∠": "\\angle ",
  "△": "\\Delta ", "Δ": "\\Delta ", "∇": "\\nabla ", "∂": "\\partial ",
  "π": "\\pi ", "α": "\\alpha ", "β": "\\beta ", "γ": "\\gamma ", "δ": "\\delta ",
  "ε": "\\varepsilon ", "ϵ": "\\varepsilon ", "ζ": "\\zeta ", "η": "\\eta ",
  "θ": "\\theta ", "λ": "\\lambda ", "μ": "\\mu ", "ν": "\\nu ", "ξ": "\\xi ",
  "ρ": "\\rho ", "σ": "\\sigma ", "τ": "\\tau ", "φ": "\\varphi ", "ϕ": "\\phi ",
  "χ": "\\chi ", "ψ": "\\psi ", "ω": "\\omega ",
  "Γ": "\\Gamma ", "Θ": "\\Theta ", "Λ": "\\Lambda ", "Ξ": "\\Xi ",
  "Π": "\\Pi ", "Σ": "\\Sigma ", "Φ": "\\Phi ", "Ψ": "\\Psi ", "Ω": "\\Omega ",
  "°": "^\\circ ", "−": "-", "–": "-", "…": "\\ldots ", "⋯": "\\cdots ",
  "≈": "\\approx ", "≡": "\\equiv ", "∼": "\\sim ", "≅": "\\cong ", "∝": "\\propto ",
  "ℝ": "\\mathbb{R}", "ℕ": "\\mathbb{N}", "ℤ": "\\mathbb{Z}", "ℚ": "\\mathbb{Q}", "ℂ": "\\mathbb{C}",
  "′": "'", "″": "''",
};

const DELIM_L = {
  "(": "\\left(", "[": "\\left[", "{": "\\left\\{", "|": "\\left|", "‖": "\\left\\|",
  "⟨": "\\left\\langle ", "⌊": "\\left\\lfloor ", "⌈": "\\left\\lceil ", "": "\\left.",
};
const DELIM_R = {
  ")": "\\right)", "]": "\\right]", "}": "\\right\\}", "|": "\\right|", "‖": "\\right\\|",
  "⟩": "\\right\\rangle", "⌋": "\\right\\rfloor", "⌉": "\\right\\rceil", "": "\\right.",
};
const NARY_MAP = {
  "∫": "\\int", "∬": "\\iint", "∭": "\\iiint", "∮": "\\oint",
  "∑": "\\sum", "∏": "\\prod", "∐": "\\coprod", "⋃": "\\bigcup", "⋂": "\\bigcap",
};
const ACCENT_MAP = {
  "\u0302": "\\widehat", "^": "\\widehat",
  "\u20d7": "\\overrightarrow", "→": "\\overrightarrow",
  "\u20d6": "\\overleftarrow", "←": "\\overleftarrow",
  "\u0304": "\\overline", "¯": "\\overline", "\u0305": "\\overline",
  "\u0303": "\\tilde", "~": "\\tilde",
  "\u0307": "\\dot", "\u0308": "\\ddot", "\u0306": "\\breve",
  "\u2322": "\\overset{\\frown}", "⌒": "\\overset{\\frown}", "\u0361": "\\overset{\\frown}",
};
const KNOWN_FUNCS = new Set([
  "sin","cos","tan","cot","sec","csc","arcsin","arccos","arctan",
  "sinh","cosh","tanh","coth","log","ln","lg","lim","max","min",
  "sup","inf","det","gcd","exp","deg","arg","mod",
]);

function localName(el) {
  return el?.localName || (el?.tagName ? el.tagName.split(":").pop() : "");
}

function findChild(el, name) {
  if (!el) return null;
  for (const ch of el.children) {
    if (localName(ch) === name) return ch;
  }
  return null;
}

function findChildren(el, name) {
  const out = [];
  if (!el) return out;
  for (const ch of el.children) {
    if (localName(ch) === name) out.push(ch);
  }
  return out;
}

function attrVal(el, defVal = "") {
  if (!el) return defVal;
  for (const attr of el.attributes) {
    const ln = attr.localName || attr.name.split(":").pop();
    if (ln === "val") return attr.value;
  }
  return defVal;
}

function convertText(txt) {
  let out = "";
  for (const ch of txt || "") out += SYMBOL_MAP[ch] ?? ch;
  return out;
}

function convertChildren(el) {
  if (!el) return "";
  let out = "";
  for (const ch of el.children) out += convertNode(ch);
  return out;
}

function convertNode(node) {
  const name = localName(node);
  if (["oMathPara","oMath","e","num","den","deg","sup","sub","lim","fName"].includes(name)) {
    return convertChildren(node);
  }
  if (name === "r") {
    const rpr = findChild(node, "rPr");
    const sty = rpr ? attrVal(findChild(rpr, "sty")) : "";
    const scr = rpr ? attrVal(findChild(rpr, "scr")) : "";
    let raw = "";
    for (const ch of node.children) {
      if (localName(ch) === "t") raw += ch.textContent || "";
    }
    const conv = convertText(raw);
    if (scr === "double-struck" && raw.trim()) return `\\mathbb{${raw.trim()}}`;
    if (sty === "b" && raw.trim()) return `\\mathbf{${conv}}`;
    return conv;
  }
  if (name === "f") {
    const num = convertChildren(findChild(node, "num"));
    const den = convertChildren(findChild(node, "den"));
    const fpr = findChild(node, "fPr");
    const ftype = fpr ? attrVal(findChild(fpr, "type")) : "";
    if (ftype === "lin") return `${num}/${den}`;
    if (ftype === "noBar") return `\\binom{${num}}{${den}}`;
    return `\\frac{${num}}{${den}}`;
  }
  if (name === "rad") {
    const deg = convertChildren(findChild(node, "deg")).trim();
    const body = convertChildren(findChild(node, "e")).trim();
    return deg ? `\\sqrt[${deg}]{${body}}` : `\\sqrt{${body}}`;
  }
  if (name === "sSup") {
    const e = convertChildren(findChild(node, "e"));
    const sup = convertChildren(findChild(node, "sup"));
    return e.length > 1 && !(e.startsWith("{") && e.endsWith("}")) ? `{${e}}^{${sup}}` : `${e}^{${sup}}`;
  }
  if (name === "sSub") {
    const e = convertChildren(findChild(node, "e"));
    const sub = convertChildren(findChild(node, "sub"));
    return e.length > 1 && !(e.startsWith("{") && e.endsWith("}")) ? `{${e}}_{${sub}}` : `${e}_{${sub}}`;
  }
  if (name === "sSubSup") {
    const e = convertChildren(findChild(node, "e"));
    const sub = convertChildren(findChild(node, "sub"));
    const sup = convertChildren(findChild(node, "sup"));
    return `${e}_{${sub}}^{${sup}}`;
  }
  if (name === "sPre") {
    const e = convertChildren(findChild(node, "e"));
    const sub = convertChildren(findChild(node, "sub"));
    const sup = convertChildren(findChild(node, "sup"));
    return `{}_{${sub}}^{${sup}}${e}`;
  }
  if (name === "d") {
    const dpr = findChild(node, "dPr");
    const begEl = dpr ? findChild(dpr, "begChr") : null;
    const endEl = dpr ? findChild(dpr, "endChr") : null;
    const sepEl = dpr ? findChild(dpr, "sepChr") : null;
    const beg = begEl ? attrVal(begEl, "") : "(";
    const end = endEl ? attrVal(endEl, "") : ")";
    const sep = sepEl ? attrVal(sepEl, "|") : "|";
    const inner = findChildren(node, "e").map((e) => convertChildren(e)).join(` ${sep} `);
    const lCmd = DELIM_L[beg] ?? (beg ? `\\left${beg}` : "\\left.");
    const rCmd = DELIM_R[end] ?? (end ? `\\right${end}` : "\\right.");
    return `${lCmd} ${inner} ${rCmd}`;
  }
  if (name === "eqArr") {
    const rows = findChildren(node, "e")
      .map((e) => convertChildren(e).trim())
      .filter(Boolean)
      .map((r) => `& ${r}`);
    return rows.length ? `\\begin{align} ${rows.join(" \\\\ ")} \\end{align}` : "";
  }
  if (name === "m") {
    const rows = findChildren(node, "mr").map((mr) =>
      findChildren(mr, "e").map((e) => convertChildren(e).trim()).join(" & ")
    );
    return `\\begin{matrix} ${rows.join(" \\\\ ")} \\end{matrix}`;
  }
  if (name === "nary") {
    const npr = findChild(node, "naryPr");
    const op = NARY_MAP[npr ? attrVal(findChild(npr, "chr"), "∫") : "∫"] || "\\int";
    const sub = convertChildren(findChild(node, "sub")).trim();
    const sup = convertChildren(findChild(node, "sup")).trim();
    const body = convertChildren(findChild(node, "e")).trim();
    return `${op}${sub ? `_{${sub}}` : ""}${sup ? `^{${sup}}` : ""} ${body}`.trim();
  }
  if (name === "acc") {
    const apr = findChild(node, "accPr");
    const cmd = ACCENT_MAP[apr ? attrVal(findChild(apr, "chr"), "\u0302") : "\u0302"] || "\\widehat";
    return `${cmd}{${convertChildren(findChild(node, "e")).trim()}}`;
  }
  if (name === "bar") {
    const bpr = findChild(node, "barPr");
    const pos = bpr ? attrVal(findChild(bpr, "pos"), "top") : "top";
    return `${pos === "bot" ? "\\underline" : "\\overline"}{${convertChildren(findChild(node, "e")).trim()}}`;
  }
  if (name === "func") {
    const fn = convertChildren(findChild(node, "fName")).trim();
    const body = convertChildren(findChild(node, "e")).trim();
    return `${KNOWN_FUNCS.has(fn) ? `\\${fn}` : fn} ${body}`.trim();
  }
  if (name === "limLow") {
    let e = convertChildren(findChild(node, "e")).trim();
    const lim = convertChildren(findChild(node, "lim")).trim();
    if (KNOWN_FUNCS.has(e)) e = `\\${e}`;
    return `${e}_{${lim}}`;
  }
  if (name === "limUpp") {
    const e = convertChildren(findChild(node, "e")).trim();
    const lim = convertChildren(findChild(node, "lim")).trim();
    return `\\overset{${lim}}{${e}}`;
  }
  if (name === "groupChr") {
    const gpr = findChild(node, "groupChrPr");
    const pos = gpr ? attrVal(findChild(gpr, "pos"), "bot") : "bot";
    const body = convertChildren(findChild(node, "e")).trim();
    return `${pos === "top" ? "\\overbrace" : "\\underbrace"}{${body}}`;
  }
  if (name === "box" || name === "borderBox" || name === "phant") {
    const body = convertChildren(findChild(node, "e")).trim();
    return name === "borderBox" ? `\\boxed{${body}}` : body;
  }
  if (name.endsWith("Pr")) return "";
  return convertChildren(node);
}

export function ommlElementToLatex(ommlNode) {
  return sanitizeMathBody(convertNode(ommlNode));
}

// Chuẩn hóa công thức Toán LaTeX & bảo vệ bảng/đơn vị cho MathJax v3

const MATH_UNICODE_MAP = {
  "≠": " \\ne ",
  "≤": " \\le ",
  "≥": " \\ge ",
  "±": " \\pm ",
  "∓": " \\mp ",
  "×": " \\times ",
  "÷": " \\div ",
  "·": " \\cdot ",
  "∙": " \\cdot ",
  "∞": " \\infty ",
  "⇒": " \\Rightarrow ",
  "⇔": " \\Leftrightarrow ",
  "→": " \\to ",
  "←": " \\leftarrow ",
  "∈": " \\in ",
  "∉": " \\notin ",
  "⊂": " \\subset ",
  "⊆": " \\subseteq ",
  "∪": " \\cup ",
  "∩": " \\cap ",
  "∅": " \\emptyset ",
  "∀": " \\forall ",
  "∃": " \\exists ",
  "⊥": " \\perp ",
  "∥": " \\parallel ",
  "∠": " \\angle ",
  "△": " \\Delta ",
  "Δ": " \\Delta ",
  "π": " \\pi ",
  "α": " \\alpha ",
  "β": " \\beta ",
  "γ": " \\gamma ",
  "δ": " \\delta ",
  "ε": " \\varepsilon ",
  "θ": " \\theta ",
  "λ": " \\lambda ",
  "μ": " \\mu ",
  "σ": " \\sigma ",
  "φ": " \\varphi ",
  "ω": " \\omega ",
  "Ω": " \\Omega ",
  "°": "^\\circ ",
  "−": "-",
  "–": "-",
  "…": "\\ldots ",
  "≈": " \\approx ",
  "≡": " \\equiv ",
  "√": "\\sqrt",
};

export function sanitizeMathBody(expr) {
  if (!expr) return "";
  let s = String(expr).trim();
  s = s.replace(/^\\displaystyle\s*/, "");
  s = s.replace(/#ne/g, "\\ne ");
  for (const [ch, rep] of Object.entries(MATH_UNICODE_MAP)) {
    if (s.includes(ch)) s = s.split(ch).join(rep);
  }
  s = s.replace(/(^|[^\\])%/g, "$1\\%");
  s = s.replace(/[ \t]{2,}/g, " ").trim();
  return s;
}

export function wrapDisplaystyle(expr) {
  const body = sanitizeMathBody(expr);
  return body ? `$\\displaystyle ${body}$` : "";
}

export function normalizeTextWithLatex(text) {
  if (!text) return "";
  const savedBlocks = [];
  let s = String(text).replace(
    /\$\$(\s*\\begin\{array\}[\s\S]*?\\end\{array\}\s*)\$\$/g,
    (_, inner) => {
      const idx = savedBlocks.length;
      savedBlocks.push(`$$${sanitizeMathBody(inner)}$$`);
      return `__SAVED_DISPLAY_BLOCK_${idx}__`;
    }
  );

  const replDisplay = (_, inner) => wrapDisplaystyle(inner);
  s = s.replace(/\\\[([\s\S]+?)\\\]/g, replDisplay);
  s = s.replace(/\\\(([\s\S]+?)\\\)/g, replDisplay);
  s = s.replace(/\$\$([\s\S]+?)\$\$/g, replDisplay);
  s = s.replace(/(?<!\\)\$([^\$]+?)(?<!\\)\$/g, (_, inner) => {
    return inner.trim() ? wrapDisplaystyle(inner) : "";
  });

  savedBlocks.forEach((blk, idx) => {
    s = s.replace(`__SAVED_DISPLAY_BLOCK_${idx}__`, blk);
  });

  const lines = s.split("\n").map((ln) => ln.replace(/[ \t]{2,}/g, " ").trim());
  const cleaned = [];
  let emptyRun = 0;
  for (const ln of lines) {
    if (ln === "") {
      emptyRun++;
      if (emptyRun <= 1) cleaned.push("");
    } else {
      emptyRun = 0;
      cleaned.push(ln);
    }
  }
  return cleaned.join("\n").trim();
}

export function normalizeShortAnswer(raw) {
  if (!raw) return "";
  let s = String(raw).trim();
  s = s.replace(/^\$\\displaystyle\s*/, "").replace(/^\$/, "").replace(/\$$/, "").trim();
  s = s.replace(/[.;:]+$/, "").replace(/[−–]/g, "-");
  if (/^-?\d+,\d+$/.test(s)) s = s.replace(",", ".");
  if (/^[-\d.,/\s]+$/.test(s)) s = s.replace(/\s+/g, "");
  return s;
}

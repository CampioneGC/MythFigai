/**
 * OMML（Office Math Markup Language）→ LaTeX 反向解析器。
 *
 * 用于点击 Word / PowerPoint 中已插入的原生公式时，把实时的 <m:oMath> 结构
 * 还原成 LaTeX，再交给可视化公式编辑器（MathLive）进行直接点击修改。
 * 不仅支持 MythFigai 插入的公式，也支持用户手工用 Office 自带公式编辑器写的原生公式。
 */

import { findNode, parseXml, textContent, XNode } from './xml';

const NARY_MAP: Record<string, string> = {
  '\u2211': '\\sum',
  '\u220f': '\\prod',
  '\u2210': '\\coprod',
  '\u222b': '\\int',
  '\u222c': '\\iint',
  '\u222d': '\\iiint',
  '\u222e': '\\oint',
  '\u22c3': '\\bigcup',
  '\u22c2': '\\bigcap',
  '\u22c0': '\\bigwedge',
  '\u22c1': '\\bigvee',
  '\u2a01': '\\bigoplus',
  '\u2a02': '\\bigotimes'
};

const ACCENT_MAP: Record<string, string> = {
  '\u0302': '\\hat',
  '^': '\\hat',
  '\u0303': '\\tilde',
  '~': '\\tilde',
  '\u0304': '\\bar',
  '\u00af': '\\bar',
  '\u0307': '\\dot',
  '\u02d9': '\\dot',
  '\u0308': '\\ddot',
  '\u00a8': '\\ddot',
  '\u030c': '\\check',
  '\u02c7': '\\check',
  '\u0301': '\\acute',
  '\u0300': '\\grave',
  '\u0306': '\\breve',
  '\u20d7': '\\vec',
  '\u2192': '\\vec'
};

const KNOWN_FUNCS = new Set([
  'sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'arcsin', 'arccos', 'arctan',
  'sinh', 'cosh', 'tanh', 'coth', 'log', 'ln', 'lg', 'exp',
  'lim', 'limsup', 'liminf', 'max', 'min', 'sup', 'inf', 'det', 'gcd', 'dim', 'ker', 'Pr', 'arg', 'deg'
]);

const UNICODE_SYMBOL_MAP: Record<string, string> = {
  '\u2212': '-',
  '\u00b1': '\\pm ',
  '\u2213': '\\mp ',
  '\u00d7': '\\times ',
  '\u00f7': '\\div ',
  '\u00b7': '\\cdot ',
  '\u22c5': '\\cdot ',
  '\u2264': '\\le ',
  '\u2265': '\\ge ',
  '\u2260': '\\ne ',
  '\u2248': '\\approx ',
  '\u2261': '\\equiv ',
  '\u221d': '\\propto ',
  '\u223c': '\\sim ',
  '\u221e': '\\infty ',
  '\u2202': '\\partial ',
  '\u2207': '\\nabla ',
  '\u2192': '\\to ',
  '\u2190': '\\leftarrow ',
  '\u2194': '\\leftrightarrow ',
  '\u21d2': '\\Rightarrow ',
  '\u21d0': '\\Leftarrow ',
  '\u21d4': '\\Leftrightarrow ',
  '\u21a6': '\\mapsto ',
  '\u2208': '\\in ',
  '\u2209': '\\notin ',
  '\u2282': '\\subset ',
  '\u2283': '\\supset ',
  '\u2286': '\\subseteq ',
  '\u2287': '\\supseteq ',
  '\u222a': '\\cup ',
  '\u2229': '\\cap ',
  '\u2200': '\\forall ',
  '\u2203': '\\exists ',
  '\u2205': '\\emptyset ',
  '\u22ef': '\\cdots ',
  '\u2026': '\\ldots ',
  '\u22ee': '\\vdots ',
  '\u22f1': '\\ddots ',
  '\u210f': '\\hbar ',
  '\u210e': 'h',
  '\u2113': '\\ell ',
  '\u211d': '\\mathbb{R}',
  '\u2124': '\\mathbb{Z}',
  '\u2115': '\\mathbb{N}',
  '\u2102': '\\mathbb{C}',
  '\u211a': '\\mathbb{Q}',
  // Greek lowercase
  '\u03b1': '\\alpha ', '\u03b2': '\\beta ', '\u03b3': '\\gamma ', '\u03b4': '\\delta ',
  '\u03b5': '\\varepsilon ', '\u03f5': '\\epsilon ', '\u03b6': '\\zeta ', '\u03b7': '\\eta ',
  '\u03b8': '\\theta ', '\u03d1': '\\vartheta ', '\u03b9': '\\iota ', '\u03ba': '\\kappa ',
  '\u03bb': '\\lambda ', '\u03bc': '\\mu ', '\u03bd': '\\nu ', '\u03be': '\\xi ',
  '\u03c0': '\\pi ', '\u03c1': '\\rho ', '\u03c3': '\\sigma ', '\u03c4': '\\tau ',
  '\u03c5': '\\upsilon ', '\u03c6': '\\varphi ', '\u03d5': '\\phi ', '\u03c7': '\\chi ',
  '\u03c8': '\\psi ', '\u03c9': '\\omega ',
  // Greek uppercase
  '\u0393': '\\Gamma ', '\u0394': '\\Delta ', '\u0398': '\\Theta ', '\u039b': '\\Lambda ',
  '\u039e': '\\Xi ', '\u03a0': '\\Pi ', '\u03a3': '\\Sigma ', '\u03a5': '\\Upsilon ',
  '\u03a6': '\\Phi ', '\u03a8': '\\Psi ', '\u03a9': '\\Omega ',
  // Thin / quad spaces
  '\u2009': '\\,', '\u2005': '\\:', '\u205f': '\\:', '\u2002': '\\;', '\u2001': '\\quad '
};

const GREEK_LOWER_LATEX = [
  '\\alpha ', '\\beta ', '\\gamma ', '\\delta ', '\\varepsilon ', '\\zeta ', '\\eta ', '\\theta ',
  '\\iota ', '\\kappa ', '\\lambda ', '\\mu ', '\\nu ', '\\xi ', 'o', '\\pi ', '\\rho ', '\\varsigma ',
  '\\sigma ', '\\tau ', '\\upsilon ', '\\varphi ', '\\chi ', '\\psi ', '\\omega '
];

const GREEK_UPPER_LATEX = [
  'A', 'B', '\\Gamma ', '\\Delta ', 'E', 'Z', 'H', '\\Theta ', 'I', 'K', '\\Lambda ', 'M', 'N',
  '\\Xi ', 'O', '\\Pi ', 'P', '\\Theta ', '\\Sigma ', 'T', '\\Upsilon ', '\\Phi ', 'X', '\\Psi ', '\\Omega '
];

/** 把 Word/PPT 规范化后的 Unicode Mathematical Alphanumerics 还原回标准 ASCII / LaTeX */
function normalizeMathText(raw: string): string {
  let out = '';
  for (const ch of raw) {
    const cp = ch.codePointAt(0)!;
    if (UNICODE_SYMBOL_MAP[ch] !== undefined) {
      out += UNICODE_SYMBOL_MAP[ch];
      continue;
    }
    // Mathematical Bold / Italic / Bold Italic / Sans / Mono Latin
    if (cp >= 0x1d400 && cp <= 0x1d419) { out += `\\mathbf{${String.fromCharCode(65 + cp - 0x1d400)}}`; continue; }
    if (cp >= 0x1d41a && cp <= 0x1d433) { out += `\\mathbf{${String.fromCharCode(97 + cp - 0x1d41a)}}`; continue; }
    if (cp >= 0x1d434 && cp <= 0x1d44d) { out += String.fromCharCode(65 + cp - 0x1d434); continue; }
    if (cp >= 0x1d44e && cp <= 0x1d467) { out += String.fromCharCode(97 + cp - 0x1d44e); continue; }
    if (cp >= 0x1d468 && cp <= 0x1d481) { out += `\\boldsymbol{${String.fromCharCode(65 + cp - 0x1d468)}}`; continue; }
    if (cp >= 0x1d482 && cp <= 0x1d49b) { out += `\\boldsymbol{${String.fromCharCode(97 + cp - 0x1d482)}}`; continue; }
    if (cp >= 0x1d49c && cp <= 0x1d4b5) { out += `\\mathcal{${String.fromCharCode(65 + cp - 0x1d49c)}}`; continue; }
    if (cp >= 0x1d504 && cp <= 0x1d51d) { out += `\\mathfrak{${String.fromCharCode(65 + cp - 0x1d504)}}`; continue; }
    if (cp >= 0x1d538 && cp <= 0x1d551) { out += `\\mathbb{${String.fromCharCode(65 + cp - 0x1d538)}}`; continue; }
    // Mathematical Italic Greek (Word 常用)
    if (cp >= 0x1d6fc && cp <= 0x1d714) { out += GREEK_LOWER_LATEX[cp - 0x1d6fc]; continue; }
    if (cp >= 0x1d6e2 && cp <= 0x1d6fa) { out += GREEK_UPPER_LATEX[cp - 0x1d6e2]; continue; }
    // Bold Greek
    if (cp >= 0x1d6c2 && cp <= 0x1d6da) { out += `\\boldsymbol{${GREEK_LOWER_LATEX[cp - 0x1d6c2].trim()}}`; continue; }
    if (cp >= 0x1d6a8 && cp <= 0x1d6c0) { out += `\\boldsymbol{${GREEK_UPPER_LATEX[cp - 0x1d6a8].trim()}}`; continue; }
    // Mathematical Bold digits
    if (cp >= 0x1d7ce && cp <= 0x1d7d7) { out += String.fromCharCode(48 + cp - 0x1d7ce); continue; }
    // Escape LaTeX specials in normal math runs
    if (ch === '{' || ch === '}' || ch === '%' || ch === '#' || ch === '&' || ch === '$') {
      out += `\\${ch}`;
      continue;
    }
    out += ch;
  }
  return out;
}

function escLatexText(s: string): string {
  return s
    .replace(/\\/g, '\\textbackslash ')
    .replace(/([{}%#&$^_])/g, '\\$1');
}

function child(n: XNode, name: string): XNode | undefined {
  return n.children.find((c) => c.name === name);
}

function childrenOf(n: XNode, name: string): XNode[] {
  return n.children.filter((c) => c.name === name);
}

function attrVal(n: XNode | undefined, fallback = ''): string {
  if (!n) return fallback;
  return n.attrs.val ?? fallback;
}

function wrapDelim(ch: string, side: 'left' | 'right'): string {
  if (!ch) return `\\${side}.`;
  if (ch === '{' || ch === '}') return `\\${side}\\${ch}`;
  if (ch === '\u2016' || ch === '||') return `\\${side}\\|`;
  if (ch === '\u27e8' || ch === '\u2329') return `\\${side}\\langle `;
  if (ch === '\u27e9' || ch === '\u232a') return `\\${side}\\rangle `;
  if (ch === '\u2308') return `\\${side}\\lceil `;
  if (ch === '\u2309') return `\\${side}\\rceil `;
  if (ch === '\u230a') return `\\${side}\\lfloor `;
  if (ch === '\u230b') return `\\${side}\\rfloor `;
  return `\\${side}${ch}`;
}

function groupIfNeeded(s: string): string {
  const t = s.trim();
  if (!t) return '{}';
  if (/^[A-Za-z0-9]$/.test(t)) return t;
  return `{${t}}`;
}

function convertNodes(nodes: XNode[]): string {
  let out = '';
  for (const n of nodes) {
    const part = convertNode(n);
    if (!part) continue;
    // 防止命令名与后续字母粘连（如 \alpha + x → \alpha x）
    if (/\\[A-Za-z]+$/.test(out) && /^[A-Za-z]/.test(part)) {
      out += ' ';
    }
    out += part;
  }
  return out;
}

function convertRun(n: XNode): string {
  const tNode = child(n, 't');
  if (!tNode) return '';
  const raw = textContent(tNode);
  if (!raw) return '';

  const mpr = child(n, 'rPr');
  // 区分 m:rPr 与 w:rPr / a:rPr（xml.ts 去掉了前缀，都会叫 rPr）
  const rprs = childrenOf(n, 'rPr');
  let nor = false;
  let scr = '';
  let sty = '';
  let color = '';
  let bold = false;

  for (const pr of rprs) {
    if (child(pr, 'nor')) nor = true;
    const scrN = child(pr, 'scr');
    if (scrN) scr = attrVal(scrN);
    const styN = child(pr, 'sty');
    if (styN) sty = attrVal(styN);
    if (child(pr, 'b') || pr.attrs.b === '1') bold = true;
    const colN = child(pr, 'color');
    if (colN && colN.attrs.val && colN.attrs.val.toLowerCase() !== 'auto') {
      color = colN.attrs.val;
    }
    const fill = child(pr, 'solidFill');
    const srgb = fill ? child(fill, 'srgbClr') : undefined;
    if (srgb?.attrs.val) color = srgb.attrs.val;
  }
  void mpr;

  let body: string;
  if (nor) {
    body = `\\text{${escLatexText(raw)}}`;
    if (bold) body = `\\textbf{${escLatexText(raw)}}`;
  } else {
    const norm = normalizeMathText(raw);
    const trimmed = norm.trim();
    if (scr === 'double-struck') body = `\\mathbb{${trimmed}}`;
    else if (scr === 'script') body = `\\mathcal{${trimmed}}`;
    else if (scr === 'fraktur') body = `\\mathfrak{${trimmed}}`;
    else if (scr === 'sans-serif') body = `\\mathsf{${trimmed}}`;
    else if (scr === 'monospace') body = `\\mathtt{${trimmed}}`;
    else if (sty === 'b' || bold) body = `\\mathbf{${trimmed}}`;
    else if (sty === 'bi') body = `\\boldsymbol{${trimmed}}`;
    else if (sty === 'p' && /^[A-Za-z]+$/.test(trimmed)) {
      body = KNOWN_FUNCS.has(trimmed) ? `\\${trimmed} ` : `\\mathrm{${trimmed}}`;
    } else {
      body = norm;
    }
  }

  if (color && /^[0-9A-Fa-f]{6}$/.test(color)) {
    body = `{\\color{#${color.toUpperCase()}}${body}}`;
  }
  return body;
}

function convertMatrix(n: XNode, env: string): string {
  const mpr = child(n, 'mPr');
  const rows = childrenOf(n, 'mr');
  if (!rows.length) return '';

  // 检测 aligned（列对齐交替 right / left）
  let finalEnv = env;
  if (!finalEnv) {
    const mcs = mpr ? child(mpr, 'mcs') : undefined;
    const aligns: string[] = [];
    if (mcs) {
      for (const mc of childrenOf(mcs, 'mc')) {
        const mcPr = child(mc, 'mcPr');
        const cnt = parseInt(attrVal(mcPr ? child(mcPr, 'count') : undefined, '1'), 10) || 1;
        const jc = attrVal(mcPr ? child(mcPr, 'mcJc') : undefined, 'center');
        for (let i = 0; i < cnt; i++) aligns.push(jc);
      }
    }
    if (aligns.length >= 2 && aligns[0] === 'right' && aligns[1] === 'left') {
      finalEnv = 'aligned';
    } else {
      finalEnv = 'matrix';
    }
  }

  const rowStrs = rows.map((row) =>
    childrenOf(row, 'e')
      .map((cell) => convertNodes(cell.children).trim())
      .join(' & ')
  );
  return `\\begin{${finalEnv}}${rowStrs.join(' \\\\ ')}\\end{${finalEnv}}`;
}

function convertNode(n: XNode): string {
  switch (n.name) {
    case 'oMath':
    case 'oMathPara':
    case 'e':
      return convertNodes(n.children);

    case 'r':
      return convertRun(n);

    case 'f': {
      const pr = child(n, 'fPr');
      const typ = attrVal(pr ? child(pr, 'type') : undefined);
      const num = convertNodes(child(n, 'num')?.children ?? []).trim();
      const den = convertNodes(child(n, 'den')?.children ?? []).trim();
      if (typ === 'noBar') return `\\binom{${num}}{${den}}`;
      return `\\frac{${num}}{${den}}`;
    }

    case 'rad': {
      const pr = child(n, 'radPr');
      const hide = attrVal(pr ? child(pr, 'degHide') : undefined);
      const deg = convertNodes(child(n, 'deg')?.children ?? []).trim();
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      if (hide === '1' || hide === 'on' || !deg) return `\\sqrt{${e}}`;
      return `\\sqrt[${deg}]{${e}}`;
    }

    case 'sSup': {
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      const sup = convertNodes(child(n, 'sup')?.children ?? []).trim();
      return `${e}^${groupIfNeeded(sup)}`;
    }

    case 'sSub': {
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      const sub = convertNodes(child(n, 'sub')?.children ?? []).trim();
      return `${e}_${groupIfNeeded(sub)}`;
    }

    case 'sSubSup': {
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      const sub = convertNodes(child(n, 'sub')?.children ?? []).trim();
      const sup = convertNodes(child(n, 'sup')?.children ?? []).trim();
      return `${e}_${groupIfNeeded(sub)}^${groupIfNeeded(sup)}`;
    }

    case 'sPre': {
      const sub = convertNodes(child(n, 'sub')?.children ?? []).trim();
      const sup = convertNodes(child(n, 'sup')?.children ?? []).trim();
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      return `{}_${groupIfNeeded(sub)}^${groupIfNeeded(sup)}${e}`;
    }

    case 'nary': {
      const pr = child(n, 'naryPr');
      const chr = attrVal(pr ? child(pr, 'chr') : undefined, '\u222b');
      const subHide = attrVal(pr ? child(pr, 'subHide') : undefined);
      const supHide = attrVal(pr ? child(pr, 'supHide') : undefined);
      const op = NARY_MAP[chr] ?? chr;
      const sub = subHide === '1' ? '' : convertNodes(child(n, 'sub')?.children ?? []).trim();
      const sup = supHide === '1' ? '' : convertNodes(child(n, 'sup')?.children ?? []).trim();
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      let res = op;
      if (sub) res += `_${groupIfNeeded(sub)}`;
      if (sup) res += `^${groupIfNeeded(sup)}`;
      return e ? `${res} ${e}` : res;
    }

    case 'func': {
      const fName = convertNodes(child(n, 'fName')?.children ?? []).trim();
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      return e ? `${fName} ${e}` : fName;
    }

    case 'limLow': {
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      const lim = convertNodes(child(n, 'lim')?.children ?? []).trim();
      return `${e}_{${lim}}`;
    }

    case 'limUpp': {
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      const lim = convertNodes(child(n, 'lim')?.children ?? []).trim();
      return `${e}^{${lim}}`;
    }

    case 'd': {
      const pr = child(n, 'dPr');
      const begNode = pr ? child(pr, 'begChr') : undefined;
      const endNode = pr ? child(pr, 'endChr') : undefined;
      const sepNode = pr ? child(pr, 'sepChr') : undefined;
      const beg = begNode ? attrVal(begNode, '') : '(';
      const end = endNode ? attrVal(endNode, '') : ')';
      const sep = sepNode ? attrVal(sepNode, '|') : '|';
      const es = childrenOf(n, 'e');

      // 定界符直接包单个矩阵 → cases / pmatrix / bmatrix / vmatrix 等
      if (es.length === 1) {
        const kids = es[0].children.filter((c) => !c.name.endsWith('Pr'));
        if (kids.length === 1 && kids[0].name === 'm') {
          if (beg === '{' && end === '') return convertMatrix(kids[0], 'cases');
          if (beg === '(' && end === ')') return convertMatrix(kids[0], 'pmatrix');
          if (beg === '[' && end === ']') return convertMatrix(kids[0], 'bmatrix');
          if (beg === '{' && end === '}') return convertMatrix(kids[0], 'Bmatrix');
          if (beg === '|' && end === '|') return convertMatrix(kids[0], 'vmatrix');
          if ((beg === '\u2016' || beg === '||') && (end === '\u2016' || end === '||')) {
            return convertMatrix(kids[0], 'Vmatrix');
          }
        }
      }

      const inner = es.map((el) => convertNodes(el.children).trim()).join(` \\middle${sep} `);
      return `${wrapDelim(beg, 'left')} ${inner} ${wrapDelim(end, 'right')}`;
    }

    case 'm':
      return convertMatrix(n, '');

    case 'acc': {
      const pr = child(n, 'accPr');
      const chr = attrVal(pr ? child(pr, 'chr') : undefined, '\u0302');
      const cmd = ACCENT_MAP[chr] ?? '\\hat';
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      return `${cmd}{${e}}`;
    }

    case 'bar': {
      const pr = child(n, 'barPr');
      const pos = attrVal(pr ? child(pr, 'pos') : undefined, 'top');
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      return pos === 'bot' ? `\\underline{${e}}` : `\\overline{${e}}`;
    }

    case 'groupChr': {
      const pr = child(n, 'groupChrPr');
      const pos = attrVal(pr ? child(pr, 'pos') : undefined, 'bot');
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      return pos === 'top' ? `\\overbrace{${e}}` : `\\underbrace{${e}}`;
    }

    case 'borderBox': {
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      return `\\boxed{${e}}`;
    }

    case 'phant': {
      const e = convertNodes(child(n, 'e')?.children ?? []).trim();
      return `\\phantom{${e}}`;
    }

    default:
      if (n.name.endsWith('Pr')) return '';
      return convertNodes(n.children);
  }
}

/** 把单个 <m:oMath> 或包含 <m:oMath> 的 XML 片段转回 LaTeX */
export function ommlToLatex(xml: string): string {
  const root = parseXml(xml);
  const math = findNode(root, (n) => n.name === 'oMath') ?? root;
  return convertNode(math).replace(/\s{2,}/g, ' ').trim();
}

/** 从 Word getOoxml() 完整 flat OPC 包中提取第一个公式并转为 LaTeX（无公式时返回 null） */
export function extractOmmlLatex(ooxml: string): { latex: string; isDisplay: boolean } | null {
  if (!ooxml || !/<[A-Za-z0-9_]*:?oMath[\s>]/.test(ooxml)) return null;
  const root = parseXml(ooxml);
  const math = findNode(root, (n) => n.name === 'oMath');
  if (!math) return null;
  const isDisplay = !!findNode(root, (n) => n.name === 'oMathPara');
  const latex = convertNode(math).replace(/\s{2,}/g, ' ').trim();
  return latex ? { latex, isDisplay } : null;
}

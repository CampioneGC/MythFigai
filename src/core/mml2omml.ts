/**
 * MathML → OMML（Office Math Markup Language）转换器。
 *
 * 目标不是"能看就行"，而是产出 Office 自己会生成的同构 XML：
 * 这样插入的公式是 Word / PowerPoint 原生公式对象，双击即可用自带公式编辑器手工修改，
 * 而不是图片或传统 OLE 对象。
 *
 * 结构映射（MathJax 输出的 Presentation MathML → OMML）：
 *   mfrac        → m:f            分数（linethickness=0 → noBar）
 *   msqrt/mroot  → m:rad          根式
 *   msup/msub/…  → m:sSup/m:sSub/m:sSubSup
 *   大运算符上下限 → m:nary         ∑ ∏ ∫ ⋃ …
 *   lim/max/min  → m:func + m:limLow/m:limUpp
 *   mtable       → m:m            矩阵 / cases / aligned
 *   定界符       → m:d            \left( \right)、\left. \right|
 *   重音         → m:acc          \hat \vec \tilde …
 *   上划线/下划线 → m:bar
 *   大括号       → m:groupChr     \overbrace \underbrace
 *   menclose box → m:borderBox
 */

import { findNode, parseXml, textContent, XNode } from './xml';

export type OmmlDialect = 'word' | 'ppt';

export interface OmmlOptions {
  /** 输出方言：word 使用 w:rPr（默认），ppt 使用 DrawingML a:rPr */
  dialect?: OmmlDialect;
  /** PPT 模式下的默认字号（pt），默认 28 */
  fontSizePt?: number;
  /** PPT 模式下的默认颜色（6 位十六进制，不带 #；留空跟随幻灯片主题色） */
  defaultColor?: string;
}

export interface ConvertResult {
  /** <m:oMath> 的内部片段 */
  inner: string;
  warnings: string[];
}

interface RunStyle {
  /** 普通文本（非数学），对应 m:nor */
  nor?: boolean;
  /** script | double-struck | fraktur | sans-serif | monospace | roman */
  scr?: string;
  /** p 竖直 / i 斜体 / b 粗体 / bi 粗斜 */
  sty?: string;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  shd?: string;
}

interface Ctx {
  color?: string;
  shd?: string;
}

interface OperatorInfo {
  ch: string;
  big: boolean;
}

interface OpPlan {
  build: (operand: string) => string;
  needsOperand: boolean;
  /** 需要跳过的后续兄弟节点数（例如函数名后面的 U+2061） */
  skip: number;
}

const MATH_FONT = '<w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>';
const WORD_CTRL_PR = `<m:ctrlPr><w:rPr>${MATH_FONT}<w:i/></w:rPr></m:ctrlPr>`;
const CJK_RE = /[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef]/;

function normalizeHexColor(c: string | undefined): string | undefined {
  if (!c) return undefined;
  const v = c.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{3}$/.test(v)) {
    return v
      .split('')
      .map((x) => x + x)
      .join('')
      .toUpperCase();
  }
  return /^[0-9a-fA-F]{6}$/.test(v) ? v.toUpperCase() : undefined;
}

interface EmitConfig {
  dialect: OmmlDialect;
  sz: number;
  defaultColor?: string;
}

function makeCtrlPr(cfg: EmitConfig): string {
  if (cfg.dialect === 'word') return WORD_CTRL_PR;
  const fill = cfg.defaultColor ? `<a:solidFill><a:srgbClr val="${cfg.defaultColor}"/></a:solidFill>` : '';
  return `<m:ctrlPr><a:rPr lang="en-US" sz="${cfg.sz}" i="1">${fill}<a:latin typeface="Cambria Math"/></a:rPr></m:ctrlPr>`;
}

/** 需要用 m:nary 表示的大运算符 */
const BIG_OPS = new Set([
  '\u2211', '\u220f', '\u2210', '\u222b', '\u222c', '\u222d', '\u222e', '\u222f', '\u2230',
  '\u22c3', '\u22c2', '\u22c0', '\u22c1', '\u2a01', '\u2a02', '\u2a04', '\u2a06',
  '\u2a0a', '\u2a0b', '\u2a0c', '\u2a0d', '\u2a0e', '\u2a0f', '\u2a10', '\u2a11', '\u2a12',
  '\u2a13', '\u2a14', '\u2a15', '\u2a16', '\u2a17', '\u2a18', '\u2a19', '\u2a1a', '\u2a1b',
  '\u2a1c', '\u2a1d', '\u2a1e', '\u2a1f', '\u2a20', '\u2a21', '\u2a22', '\u2a23', '\u2a24',
  '\u2a25', '\u2a26', '\u2a27', '\u2a28', '\u2a29', '\u2a2a', '\u2a2b', '\u2a2c', '\u2a2d',
  '\u2a2e', '\u2a2f', '\u2a30', '\u2a31', '\u2a32', '\u2a33', '\u2a34', '\u2a35', '\u2a36',
  '\u2a37', '\u2a38', '\u2a39', '\u2a3a', '\u2a3b', '\u2a3c', '\u2a3d', '\u2a3e', '\u2a3f'
]);

/** 习惯上把上下限写在上下方的"具名运算符" */
const LIMIT_OPS = new Set([
  'lim', 'limsup', 'liminf', 'lim sup', 'lim inf', 'max', 'min', 'sup', 'inf',
  'det', 'gcd', 'pr', 'argmax', 'argmin', 'arg max', 'arg min'
]);

/** MathJax 输出的重音字符 → OMML m:acc 的 chr */
const ACCENT_CHR: Record<string, string> = {
  '^': '\u0302',
  '~': '\u0303',
  '\u00af': '\u0304',
  '\u02d9': '\u0307',
  '\u00a8': '\u0308',
  '\u02c7': '\u030c',
  '\u00b4': '\u0301',
  '`': '\u0300',
  '\u02d8': '\u0306',
  '\u2192': '\u20d7',
  '\u2190': '\u20d6',
  '\u2194': '\u20e1'
};

const REL_CHARS = new Set([
  '=', '<', '>', '\u2264', '\u2265', '\u2260', '\u2248', '\u2261', '\u2192', '\u2190', '\u2194',
  '\u21d2', '\u21d0', '\u21d4', '\u2208', '\u2209', '\u2282', '\u2283', '\u2286', '\u2287',
  '\u221d', '\u223c', '\u2243', '\u2245', '\u21a6', '\u27f6', '\u27f5', '\u27f9', '\u27f8'
]);

const COLOR_NAMES: Record<string, string> = {
  black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF',
  yellow: 'FFFF00', cyan: '00FFFF', magenta: 'FF00FF', gray: '808080', grey: '808080',
  orange: 'FFA500', purple: '800080', brown: 'A52A2A', darkred: '8B0000',
  darkblue: '00008B', darkgreen: '006400', lightgray: 'D3D3D3', lightgrey: 'D3D3D3',
  teal: '008080', navy: '000080', maroon: '800000', olive: '808000', silver: 'C0C0C0',
  lime: '00FF00', aqua: '00FFFF', fuchsia: 'FF00FF', violet: 'EE82EE', pink: 'FFC0CB'
};

const SKIP_TAGS = new Set(['annotation', 'annotation-xml']);

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function texClass(n: XNode): string {
  return n.attrs['data-mjx-texclass'] || '';
}

/** 透过 mrow / mstyle / mpadded 单层包装取到 mo 节点 */
function unwrapMo(node: XNode | undefined | null): XNode | null {
  let n = node ?? null;
  for (let i = 0; i < 5 && n; i++) {
    if (n.name === 'mo') return n;
    if ((n.name === 'mrow' || n.name === 'mstyle' || n.name === 'mpadded') && n.children.length === 1) {
      n = n.children[0];
      continue;
    }
    return null;
  }
  return null;
}

function isOpen(n: XNode | undefined): boolean {
  const mo = unwrapMo(n);
  return !!mo && texClass(mo) === 'OPEN';
}

function isClose(n: XNode | undefined): boolean {
  const mo = unwrapMo(n);
  return !!mo && texClass(mo) === 'CLOSE';
}

function isNoneMo(n: XNode | undefined): boolean {
  const mo = unwrapMo(n);
  if (!mo) return false;
  if (texClass(mo) === 'NONE') return true;
  const t = textContent(mo).trim();
  return t === '\u2061' || t === '\u2062' || t === '\u2063' || t === '\u2064';
}

function isStopToken(n: XNode): boolean {
  const mo = unwrapMo(n);
  if (!mo) return false;
  const tc = texClass(mo);
  if (tc === 'REL' || tc === 'PUNCT' || tc === 'CLOSE' || tc === 'SEP') return true;
  return REL_CHARS.has(textContent(mo).trim());
}

function isMultiLetter(t: string): boolean {
  return /^[A-Za-z][A-Za-z\s]*[A-Za-z]$/.test(t) && t.length > 1;
}

function variantStyle(v: string | undefined): RunStyle {
  switch (v) {
    case 'normal':
      return { sty: 'p' };
    case 'bold':
      return { sty: 'b' };
    case 'italic':
      return { sty: 'i' };
    case 'bold-italic':
      return { sty: 'bi' };
    case 'double-struck':
      return { scr: 'double-struck', sty: 'p' };
    case 'script':
      return { scr: 'script', sty: 'p' };
    case 'fraktur':
      return { scr: 'fraktur', sty: 'p' };
    case 'sans-serif':
      return { scr: 'sans-serif', sty: 'p' };
    case 'monospace':
      return { scr: 'monospace', sty: 'p' };
    default:
      return {};
  }
}

function mjxVariantStyle(v: string | undefined): RunStyle {
  switch (v) {
    case '-tex-calligraphic':
      return { scr: 'script', sty: 'p' };
    case '-tex-mathit':
      return { sty: 'i' };
    case '-tex-mathrm':
      return { sty: 'p' };
    case '-tex-mathsf':
      return { scr: 'sans-serif', sty: 'p' };
    case '-tex-mathtt':
      return { scr: 'monospace', sty: 'p' };
    default:
      return {};
  }
}

function toHexColor(c: string | undefined): string | undefined {
  if (!c) return undefined;
  const v = c.trim().toLowerCase();
  if (v.startsWith('#')) {
    let h = v.slice(1);
    if (h.length === 3) h = h.split('').map((x) => x + x).join('');
    return /^[0-9a-f]{6}$/.test(h) ? h.toUpperCase() : undefined;
  }
  return COLOR_NAMES[v];
}

function parseEm(width: string | undefined): number | null {
  if (!width) return null;
  const m = /^(-?\d*\.?\d+)\s*(em|ex|pt|px)?$/.exec(width.trim());
  if (!m) return null;
  const v = parseFloat(m[1]);
  switch (m[2]) {
    case 'ex':
      return v * 0.5;
    case 'pt':
      return v / 10;
    case 'px':
      return v / 12;
    default:
      return v;
  }
}

function emitRun(text: string, st: RunStyle, cfg: EmitConfig): string {
  if (!text) return '';
  const mpr: string[] = [];
  if (st.nor) mpr.push('<m:nor/>');
  if (st.scr) mpr.push(`<m:scr m:val="${st.scr}"/>`);
  if (st.sty) mpr.push(`<m:sty m:val="${st.sty}"/>`);

  const preserve = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : '';

  if (cfg.dialect === 'ppt') {
    const lang = CJK_RE.test(text) ? 'zh-CN' : 'en-US';
    const attrs = [`lang="${lang}"`, `sz="${cfg.sz}"`];
    if (st.bold) attrs.push('b="1"');
    if (st.italic) attrs.push('i="1"');

    const children: string[] = [];
    const color = st.color ?? cfg.defaultColor;
    if (color) children.push(`<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`);
    if (st.shd) children.push(`<a:highlight><a:srgbClr val="${st.shd}"/></a:highlight>`);
    if (!st.nor) children.push('<a:latin typeface="Cambria Math"/>');

    const arpr = children.length
      ? `<a:rPr ${attrs.join(' ')}>${children.join('')}</a:rPr>`
      : `<a:rPr ${attrs.join(' ')}/>`;

    return `<m:r>${mpr.length ? `<m:rPr>${mpr.join('')}</m:rPr>` : ''}${arpr}<m:t${preserve}>${esc(text)}</m:t></m:r>`;
  }

  const wpr: string[] = [];
  if (!st.nor) wpr.push(MATH_FONT);
  if (st.bold) wpr.push('<w:b/>');
  if (st.italic) wpr.push('<w:i/>');
  if (st.color) wpr.push(`<w:color w:val="${st.color}"/>`);
  if (st.shd) wpr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${st.shd}"/>`);

  return (
    `<m:r>` +
    (mpr.length ? `<m:rPr>${mpr.join('')}</m:rPr>` : '') +
    (wpr.length ? `<w:rPr>${wpr.join('')}</w:rPr>` : '') +
    `<m:t${preserve}>${esc(text)}</m:t></m:r>`
  );
}

const bar = (e: string, pos: 'top' | 'bot', ctrlPr: string) =>
  `<m:bar><m:barPr><m:pos m:val="${pos}"/>${ctrlPr}</m:barPr><m:e>${e}</m:e></m:bar>`;

const acc = (e: string, chr: string, ctrlPr: string) =>
  `<m:acc><m:accPr><m:chr m:val="${esc(chr)}"/>${ctrlPr}</m:accPr><m:e>${e}</m:e></m:acc>`;

const groupChr = (e: string, chr: string, pos: 'top' | 'bot', ctrlPr: string) =>
  `<m:groupChr><m:groupChrPr><m:chr m:val="${esc(chr)}"/><m:pos m:val="${pos}"/>` +
  `<m:vertJc m:val="${pos === 'top' ? 'bot' : 'top'}"/>${ctrlPr}</m:groupChrPr><m:e>${e}</m:e></m:groupChr>`;

const limLow = (e: string, lim: string, ctrlPr: string) =>
  `<m:limLow><m:limLowPr>${ctrlPr}</m:limLowPr><m:e>${e}</m:e><m:lim>${lim}</m:lim></m:limLow>`;

const limUpp = (e: string, lim: string, ctrlPr: string) =>
  `<m:limUpp><m:limUppPr>${ctrlPr}</m:limUppPr><m:e>${e}</m:e><m:lim>${lim}</m:lim></m:limUpp>`;

const sSup = (e: string, sup: string, ctrlPr: string) =>
  `<m:sSup><m:sSupPr>${ctrlPr}</m:sSupPr><m:e>${e}</m:e><m:sup>${sup}</m:sup></m:sSup>`;

const sSub = (e: string, sub: string, ctrlPr: string) =>
  `<m:sSub><m:sSubPr>${ctrlPr}</m:sSubPr><m:e>${e}</m:e><m:sub>${sub}</m:sub></m:sSub>`;

const sSubSup = (e: string, sub: string, sup: string, ctrlPr: string) =>
  `<m:sSubSup><m:sSubSupPr>${ctrlPr}</m:sSubSupPr><m:e>${e}</m:e>` +
  `<m:sub>${sub}</m:sub><m:sup>${sup}</m:sup></m:sSubSup>`;

const func = (fName: string, e: string, ctrlPr: string) =>
  `<m:func><m:funcPr>${ctrlPr}</m:funcPr><m:fName>${fName}</m:fName><m:e>${e}</m:e></m:func>`;

function nary(
  ch: string,
  limLoc: 'undOvr' | 'subSup',
  sub: string,
  sup: string,
  operand: string,
  ctrlPr: string
): string {
  const pr = [`<m:chr m:val="${esc(ch)}"/>`, `<m:limLoc m:val="${limLoc}"/>`, '<m:grow m:val="1"/>'];
  if (!sub) pr.push('<m:subHide m:val="1"/>');
  if (!sup) pr.push('<m:supHide m:val="1"/>');
  pr.push(ctrlPr);
  return `<m:nary><m:naryPr>${pr.join('')}</m:naryPr><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup><m:e>${operand}</m:e></m:nary>`;
}

export class MmlToOmml {
  readonly warnings: string[] = [];
  private readonly cfg: EmitConfig;
  private readonly ctrlPr: string;

  constructor(opts: OmmlOptions = {}) {
    const fontSizePt = Math.max(8, Math.min(200, opts.fontSizePt ?? 28));
    this.cfg = {
      dialect: opts.dialect ?? 'word',
      sz: Math.round(fontSizePt * 100),
      defaultColor: normalizeHexColor(opts.defaultColor)
    };
    this.ctrlPr = makeCtrlPr(this.cfg);
  }

  private run(text: string, st: RunStyle = {}): string {
    return emitRun(text, st, this.cfg);
  }

  convert(mml: string): string {
    const root = parseXml(mml);
    const math = findNode(root, (n) => n.name === 'math') ?? root;
    return this.list(math.children, {});
  }

  // ---------- 容器 ----------

  /** 处理一组兄弟节点：先识别整体定界符，再逐个转换 */
  private list(nodes: XNode[], ctx: Ctx): string {
    const items = nodes.filter((n) => !SKIP_TAGS.has(n.name));
    if (items.length >= 2 && isOpen(items[0]) && isClose(items[items.length - 1])) {
      return this.delimiter(items, ctx);
    }
    return this.sequence(items, ctx);
  }

  private delimiter(items: XNode[], ctx: Ctx): string {
    const open = unwrapMo(items[0])!;
    const close = unwrapMo(items[items.length - 1])!;
    const beg = textContent(open).trim();
    const end = textContent(close).trim();

    const groups: XNode[][] = [[]];
    let sep = '';
    for (const it of items.slice(1, -1)) {
      const mo = unwrapMo(it);
      if (mo && texClass(mo) === 'SEP') {
        sep = textContent(mo).trim() || '|';
        groups.push([]);
        continue;
      }
      groups[groups.length - 1].push(it);
    }

    const pr = [`<m:begChr m:val="${esc(beg)}"/>`, `<m:endChr m:val="${esc(end)}"/>`];
    if (groups.length > 1) pr.push(`<m:sepChr m:val="${esc(sep)}"/>`);
    pr.push(this.ctrlPr);
    const es = groups.map((g) => `<m:e>${this.sequence(g, ctx)}</m:e>`).join('');
    return `<m:d><m:dPr>${pr.join('')}</m:dPr>${es}</m:d>`;
  }

  private sequence(items: XNode[], ctx: Ctx): string {
    let out = '';
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      const plan = this.detectOperator(it, items[i + 1], ctx);
      if (plan) {
        let next = i + 1 + plan.skip;
        let operand = '';
        if (plan.needsOperand) {
          const o = this.operand(items, next, ctx);
          operand = o.xml;
          next = o.end;
        }
        out += plan.build(operand);
        i = next - 1;
        continue;
      }
      out += this.node(it, ctx);
    }
    return out;
  }

  /** 运算符/函数名之后要吞掉的操作数：一直吃到关系符、标点或右定界符为止 */
  private operand(items: XNode[], start: number, ctx: Ctx): { xml: string; end: number } {
    let end = start;
    while (end < items.length && !isStopToken(items[end])) end++;
    return { xml: this.list(items.slice(start, end), ctx), end };
  }

  // ---------- 运算符识别 ----------

  private baseOperator(base: XNode | undefined): OperatorInfo | null {
    const mo = unwrapMo(base);
    if (!mo) return null;
    const text = textContent(mo).trim();
    if (!text) return null;
    if (BIG_OPS.has(text)) return { ch: text, big: true };
    const tc = texClass(mo);
    if (tc === 'OP' || mo.attrs.movablelimits !== undefined) {
      if (LIMIT_OPS.has(text.toLowerCase().replace(/\s+/g, ' '))) return { ch: text, big: false };
    }
    return null;
  }

  private detectOperator(it: XNode, next: XNode | undefined, ctx: Ctx): OpPlan | null {
    const ln = it.name;

    if (ln === 'munder' || ln === 'mover' || ln === 'munderover') {
      const under = ln === 'munder' ? it.children[1] : ln === 'munderover' ? it.children[1] : undefined;
      const over = ln === 'mover' ? it.children[1] : ln === 'munderover' ? it.children[2] : undefined;
      const op = this.baseOperator(it.children[0]);
      if (op) {
        const subXml = under ? this.list([under], ctx) : '';
        const supXml = over ? this.list([over], ctx) : '';
        if (op.big) {
          return {
            needsOperand: true,
            skip: 0,
            build: (operand) => nary(op.ch, 'undOvr', subXml, supXml, operand, this.ctrlPr)
          };
        }
        const fName = this.limitName(op.ch, subXml, supXml);
        return { needsOperand: true, skip: 0, build: (operand) => func(fName, operand, this.ctrlPr) };
      }
    }

    if (ln === 'msub' || ln === 'msup' || ln === 'msubsup') {
      const op = this.baseOperator(it.children[0]);
      if (op && op.big) {
        const subNode = ln === 'msup' ? undefined : it.children[1];
        const supNode = ln === 'msub' ? undefined : it.children[ln === 'msubsup' ? 2 : 1];
        const subXml = subNode ? this.list([subNode], ctx) : '';
        const supXml = supNode ? this.list([supNode], ctx) : '';
        return {
          needsOperand: true,
          skip: 0,
          build: (operand) => nary(op.ch, 'subSup', subXml, supXml, operand, this.ctrlPr)
        };
      }
    }

    if (next && isNoneMo(next) && this.isFunctionName(it)) {
      const fName = this.node(it, ctx);
      return { needsOperand: true, skip: 1, build: (operand) => func(fName, operand, this.ctrlPr) };
    }

    return null;
  }

  private isFunctionName(n: XNode): boolean {
    if (n.name !== 'mi' && n.name !== 'mo') return false;
    const t = textContent(n).trim();
    return isMultiLetter(t);
  }

  private limitName(name: string, sub: string, sup: string): string {
    let e = this.run(name, { sty: 'p' });
    if (sub) e = limLow(e, sub, this.ctrlPr);
    if (sup) e = limUpp(e, sup, this.ctrlPr);
    return e;
  }

  // ---------- 单节点 ----------

  private node(n: XNode, ctx: Ctx): string {
    switch (n.name) {
      case 'math':
      case 'mrow':
        return this.list(n.children, ctx);
      case 'mi':
      case 'mn':
      case 'mo':
      case 'mtext':
      case 'ms':
        return this.token(n, ctx);
      case 'mspace':
        return this.space(n);
      case 'mfrac':
        return this.frac(n, ctx);
      case 'msqrt':
      case 'mroot':
        return this.rad(n, ctx);
      case 'msup':
        return sSup(this.list(n.children.slice(0, 1), ctx), this.list(n.children.slice(1, 2), ctx), this.ctrlPr);
      case 'msub':
        return sSub(this.list(n.children.slice(0, 1), ctx), this.list(n.children.slice(1, 2), ctx), this.ctrlPr);
      case 'msubsup':
        return sSubSup(
          this.list(n.children.slice(0, 1), ctx),
          this.list(n.children.slice(1, 2), ctx),
          this.list(n.children.slice(2, 3), ctx),
          this.ctrlPr
        );
      case 'munder':
      case 'mover':
      case 'munderover':
        return this.underOver(n, ctx);
      case 'mtable':
        return this.table(n, ctx);
      case 'mstyle':
      case 'mpadded':
        return this.styled(n, ctx);
      case 'semantics':
        return this.list(
          n.children.filter((c) => c.name !== 'annotation' && c.name !== 'annotation-xml'),
          ctx
        );
      case 'menclose':
        return this.enclose(n, ctx);
      case 'mphantom':
        return `<m:phant><m:phantPr><m:show m:val="0"/></m:phantPr><m:e>${this.list(n.children, ctx)}</m:e></m:phant>`;
      case 'mfenced':
        return this.fenced(n, ctx);
      case 'mmultiscripts':
        return this.multiscripts(n, ctx);
      case 'merror': {
        const msg = textContent(n).trim().slice(0, 120);
        this.warnings.push(`LaTeX 解析警告：${msg}`);
        return this.run(msg, { nor: true });
      }
      case 'annotation':
      case 'annotation-xml':
      case 'mprescripts':
        return '';
      default:
        return this.list(n.children, ctx);
    }
  }

  private styleOf(n: XNode, ctx: Ctx): RunStyle {
    const st: RunStyle = { ...mjxVariantStyle(n.attrs['data-mjx-variant']), ...variantStyle(n.attrs.mathvariant) };
    const color = toHexColor(n.attrs.mathcolor ?? ctx.color);
    if (color) st.color = color;
    const shd = toHexColor(n.attrs.mathbackground ?? ctx.shd);
    if (shd) st.shd = shd;
    return st;
  }

  private token(n: XNode, ctx: Ctx): string {
    const raw = textContent(n);

    if (n.name === 'mo') {
      if (isNoneMo(n)) return '';
      const t = raw.trim();
      if (!t) return '';
      const st = this.styleOf(n, ctx);
      if (!st.sty && isMultiLetter(t)) st.sty = 'p';
      return this.run(t, st);
    }

    if (n.name === 'mtext' || n.name === 'ms') {
      if (!raw) return '';
      const st: RunStyle = { nor: true };
      const color = toHexColor(n.attrs.mathcolor ?? ctx.color);
      if (color) st.color = color;
      if (n.attrs.mathvariant === 'bold' || n.attrs['data-mjx-variant'] === '-tex-mathbf') st.bold = true;
      if (n.attrs.mathvariant === 'italic') st.italic = true;
      return this.run(raw, st);
    }

    if (!raw.trim()) return '';
    const st = this.styleOf(n, ctx);
    if (!st.sty && !st.scr && isMultiLetter(raw.trim())) st.sty = 'p';
    return this.run(raw, st);
  }

  private space(n: XNode): string {
    const em = parseEm(n.attrs.width);
    if (em === null || em <= 0) return '';
    let ch: string;
    if (em < 0.19) ch = '\u2009';
    else if (em < 0.28) ch = '\u2005';
    else if (em < 0.45) ch = '\u205f';
    else if (em < 0.75) ch = '\u2002';
    else if (em < 1.5) ch = '\u2001';
    else ch = '\u2001'.repeat(Math.max(1, Math.round(em)));
    return this.run(ch, { sty: 'p' });
  }

  private frac(n: XNode, ctx: Ctx): string {
    const num = this.list(n.children.slice(0, 1), ctx);
    const den = this.list(n.children.slice(1, 2), ctx);
    const lt = (n.attrs.linethickness || '').trim();
    const type = lt === '0' || lt === '0pt' || lt === '0px' ? 'noBar' : n.attrs.bevelled === 'true' ? 'skw' : '';
    return (
      `<m:f><m:fPr>${type ? `<m:type m:val="${type}"/>` : ''}${this.ctrlPr}</m:fPr>` +
      `<m:num>${num}</m:num><m:den>${den}</m:den></m:f>`
    );
  }

  private rad(n: XNode, ctx: Ctx): string {
    const isRoot = n.name === 'mroot';
    const e = isRoot ? this.list(n.children.slice(0, 1), ctx) : this.list(n.children, ctx);
    const deg = isRoot ? this.list(n.children.slice(1, 2), ctx) : '';
    return (
      `<m:rad><m:radPr>${deg ? '' : '<m:degHide m:val="1"/>'}${this.ctrlPr}</m:radPr>` +
      `<m:deg>${deg}</m:deg><m:e>${e}</m:e></m:rad>`
    );
  }

  private accentCharOf(node: XNode | undefined): string | null {
    const mo = unwrapMo(node);
    if (!mo) return null;
    const t = textContent(mo).trim();
    if (!t) return null;
    if (t === '\u23de' || t === '\u23df' || t === '\u2015') return t;
    return ACCENT_CHR[t] ? t : null;
  }

  private underOver(n: XNode, ctx: Ctx): string {
    const base = n.children[0];
    const under = n.name === 'munder' || n.name === 'munderover' ? n.children[1] : undefined;
    const over = n.name === 'mover' ? n.children[1] : n.name === 'munderover' ? n.children[2] : undefined;
    const baseXml = this.list([base], ctx);

    if (over) {
      const ch = this.accentCharOf(over);
      if (ch === '\u23de') return groupChr(baseXml, '\u23de', 'top', this.ctrlPr);
      if (ch === '\u2015') return bar(baseXml, 'top', this.ctrlPr);
      if (ch) return acc(baseXml, ACCENT_CHR[ch], this.ctrlPr);
    }
    if (under) {
      const ch = this.accentCharOf(under);
      if (ch === '\u23df') return groupChr(baseXml, '\u23df', 'bot', this.ctrlPr);
      if (ch === '\u2015') return bar(baseXml, 'bot', this.ctrlPr);
    }

    let e = baseXml;
    if (under) e = limLow(e, this.list([under], ctx), this.ctrlPr);
    if (over) e = limUpp(e, this.list([over], ctx), this.ctrlPr);
    return e;
  }

  private table(n: XNode, ctx: Ctx): string {
    const rows = n.children.filter((c) => c.name === 'mtr');
    if (!rows.length) return '';
    const cells = rows.map((r) => r.children.filter((c) => c.name === 'mtd'));
    const ncols = Math.max(1, ...cells.map((c) => c.length));

    const tableAlign = (n.attrs.columnalign || '').trim().split(/\s+/).filter(Boolean);
    const aligns: string[] = [];
    for (let c = 0; c < ncols; c++) {
      let a = '';
      for (const row of cells) {
        const cell = row[c];
        if (cell?.attrs.columnalign) {
          a = cell.attrs.columnalign;
          break;
        }
      }
      if (!a) a = tableAlign[c] || 'center';
      aligns.push(a === 'left' || a === 'right' ? a : 'center');
    }

    const mcs: string[] = [];
    for (let i = 0; i < ncols; ) {
      let j = i;
      while (j + 1 < ncols && aligns[j + 1] === aligns[i]) j++;
      mcs.push(`<m:mc><m:mcPr><m:count m:val="${j - i + 1}"/><m:mcJc m:val="${aligns[i]}"/></m:mcPr></m:mc>`);
      i = j + 1;
    }

    const mr = cells
      .map((row) => {
        let es = '';
        for (let c = 0; c < ncols; c++) {
          es += `<m:e>${row[c] ? this.list(row[c].children, ctx) : ''}</m:e>`;
        }
        return `<m:mr>${es}</m:mr>`;
      })
      .join('');

    return `<m:m><m:mPr><m:mcs>${mcs.join('')}</m:mcs>${this.ctrlPr}</m:mPr>${mr}</m:m>`;
  }

  private styled(n: XNode, ctx: Ctx): string {
    const next: Ctx = { ...ctx };
    if (n.attrs.mathcolor) next.color = n.attrs.mathcolor;
    if (n.attrs.mathbackground) next.shd = n.attrs.mathbackground;
    return this.list(n.children, next);
  }

  private enclose(n: XNode, ctx: Ctx): string {
    const notation = (n.attrs.notation || '').trim();
    const e = this.list(n.children, ctx);
    if (!e) return '';
    if (/(^|\s)(box|roundedbox)(\s|$)/.test(notation)) {
      return `<m:borderBox><m:borderBoxPr>${this.ctrlPr}</m:borderBoxPr><m:e>${e}</m:e></m:borderBox>`;
    }
    if (/(^|\s)top(\s|$)/.test(notation)) return bar(e, 'top', this.ctrlPr);
    if (/(^|\s)bottom(\s|$)/.test(notation)) return bar(e, 'bot', this.ctrlPr);
    return e;
  }

  private fenced(n: XNode, ctx: Ctx): string {
    const open = n.attrs.open ?? '(';
    const close = n.attrs.close ?? ')';
    const seps = (n.attrs.separators ?? ',').split('');
    const es = n.children.map((c) => `<m:e>${this.list([c], ctx)}</m:e>`).join('');
    const pr = [`<m:begChr m:val="${esc(open)}"/>`, `<m:endChr m:val="${esc(close)}"/>`];
    if (n.children.length > 1) pr.push(`<m:sepChr m:val="${esc(seps[0] ?? '|')}"/>`);
    pr.push(this.ctrlPr);
    return `<m:d><m:dPr>${pr.join('')}</m:dPr>${es}</m:d>`;
  }

  private multiscripts(n: XNode, ctx: Ctx): string {
    const kids = n.children;
    if (!kids.length) return '';
    const preIdx = kids.findIndex((c) => c.name === 'mprescripts');
    const post = preIdx === -1 ? kids.slice(1) : kids.slice(1, preIdx);
    const pre = preIdx === -1 ? [] : kids.slice(preIdx + 1);

    let e = this.list([kids[0]], ctx);
    if (post.length >= 2) e = sSubSup(e, this.list([post[0]], ctx), this.list([post[1]], ctx), this.ctrlPr);
    if (pre.length >= 2) {
      e =
        `<m:sPre><m:sPrePr>${this.ctrlPr}</m:sPrePr><m:sub>${this.list([pre[0]], ctx)}</m:sub>` +
        `<m:sup>${this.list([pre[1]], ctx)}</m:sup><m:e>${e}</m:e></m:sPre>`;
    }
    return e;
  }
}

/** MathML 字符串 → OMML 片段 */
export function mathmlToOmml(mml: string, opts: OmmlOptions = {}): ConvertResult {
  const conv = new MmlToOmml(opts);
  const inner = conv.convert(mml);
  return { inner, warnings: conv.warnings };
}

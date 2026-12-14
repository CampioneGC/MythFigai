/**
 * 对外统一入口：LaTeX → Word OOXML / PowerPoint DrawingML OMML。
 */

import { mathmlToOmml } from './mml2omml';
import { buildOoxml } from './ooxml';
import { texToMathML } from './tex';

export { mathmlToOmml, type OmmlDialect, type OmmlOptions } from './mml2omml';
export { buildOoxml, buildMythTag, parseMythTag, type MythTagMeta } from './ooxml';
export { ommlToLatex, extractOmmlLatex } from './omml2tex';
export { texToMathML, TexSyntaxError } from './tex';

export interface ConvertOptions {
  /** 独立成行的显示公式（默认 true）；false 为行内公式 */
  display?: boolean;
  /** 公式编号，例如 "(1)"；仅显示公式支持 */
  number?: string;
  /** 是否用不可见 Word 内容控件包裹（默认 true；原位更新已有控件时传 false） */
  wrapControl?: boolean;
}

export interface PptConvertOptions {
  /** 独立显示公式（默认 true）；false 为行内公式 */
  display?: boolean;
  /** PPT 默认字号（pt），默认 28 */
  fontSizePt?: number;
  /** 默认字体颜色（6 位十六进制，不带 #；留空跟随幻灯片主题色） */
  color?: string;
}

export interface LatexConvertResult {
  /** 交给 Office.js insertOoxml 的完整 flat OPC 包 */
  ooxml: string;
  /** <m:oMath>…</m:oMath>，便于调试与单元测试 */
  omml: string;
  mathml: string;
  warnings: string[];
}

export interface PptConvertResult {
  /** <m:oMath> 内部片段（使用 DrawingML a:rPr） */
  ommlInner: string;
  /** <m:oMath>…</m:oMath> */
  omml: string;
  mathml: string;
  warnings: string[];
}

export function latexToOoxml(tex: string, opts: ConvertOptions = {}): LatexConvertResult {
  const display = opts.display !== false;
  const mathml = texToMathML(tex, display);
  const { inner, warnings } = mathmlToOmml(mathml, { dialect: 'word' });
  const ooxml = buildOoxml(inner, {
    display,
    number: opts.number,
    wrapControl: opts.wrapControl
  });
  return { ooxml, omml: `<m:oMath>${inner}</m:oMath>`, mathml, warnings };
}

export function latexToPptOmml(tex: string, opts: PptConvertOptions = {}): PptConvertResult {
  const display = opts.display !== false;
  const mathml = texToMathML(tex, display);
  const { inner, warnings } = mathmlToOmml(mathml, {
    dialect: 'ppt',
    fontSizePt: opts.fontSizePt ?? 28,
    defaultColor: opts.color
  });
  return { ommlInner: inner, omml: `<m:oMath>${inner}</m:oMath>`, mathml, warnings };
}

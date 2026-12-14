/**
 * LaTeX → MathML（MathJax v3，纯 JS，无 DOM 依赖）。
 * 只取 Presentation MathML，后续交给 mml2omml。
 */

import { mathjax } from 'mathjax-full/js/mathjax.js';
import { TeX } from 'mathjax-full/js/input/tex.js';
import { AllPackages } from 'mathjax-full/js/input/tex/AllPackages.js';
import { liteAdaptor } from 'mathjax-full/js/adaptors/liteAdaptor.js';
import { RegisterHTMLHandler } from 'mathjax-full/js/handlers/html.js';
import { SerializedMmlVisitor } from 'mathjax-full/js/core/MmlTree/SerializedMmlVisitor.js';

let doc: ReturnType<typeof mathjax.document> | null = null;
let visitor: SerializedMmlVisitor | null = null;

function ensure() {
  if (doc && visitor) return { doc, visitor };
  const adaptor = liteAdaptor();
  RegisterHTMLHandler(adaptor);
  // bussproofs 需要输出端提供 getBBox()，我们只要 MathML，剔除即可
  const tex = new TeX({ packages: AllPackages.filter((p) => p !== 'bussproofs') });
  doc = mathjax.document('', { InputJax: tex });
  visitor = new SerializedMmlVisitor();
  return { doc, visitor };
}

export class TexSyntaxError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'TexSyntaxError';
  }
}

/** 把 LaTeX 源码转成 MathML 字符串 */
export function texToMathML(tex: string, display = true): string {
  const { doc: d, visitor: v } = ensure();
  const src = tex.trim();
  if (!src) return '<math xmlns="http://www.w3.org/1998/Math/MathML"></math>';
  try {
    const node = d.convert(src, { display, end: 'math' });
    return v.visitTree(node);
  } catch (e) {
    throw new TexSyntaxError(e instanceof Error ? e.message : String(e));
  }
}

import { mathjax } from 'mathjax-full/js/mathjax.js';
import { TeX } from 'mathjax-full/js/input/tex.js';
import { AllPackages } from 'mathjax-full/js/input/tex/AllPackages.js';
import { liteAdaptor } from 'mathjax-full/js/adaptors/liteAdaptor.js';
import { RegisterHTMLHandler } from 'mathjax-full/js/handlers/html.js';
import { SerializedMmlVisitor } from 'mathjax-full/js/core/MmlTree/SerializedMmlVisitor.js';

const adaptor = liteAdaptor();
RegisterHTMLHandler(adaptor);
const tex = new TeX({ packages: AllPackages.filter((p) => p !== 'bussproofs') });
const doc = mathjax.document('', { InputJax: tex });
const visitor = new SerializedMmlVisitor();

const tests = process.argv.slice(2).length
  ? process.argv.slice(2)
  : [
      '\\frac{a}{b}',
      '\\sqrt{x}',
      '\\sqrt[3]{x}',
      'x^2',
      'x_i^2',
      '\\sum_{i=1}^{n} i',
      '\\int_0^\\infty f(x)dx',
      '\\lim_{x\\to 0} f(x)',
      '\\left( \\frac{a}{b} \\right)',
      '\\left[ x \\right]',
      '\\left\\{ x \\right\\}',
      '\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}',
      '\\begin{cases} x, & x>0 \\\\ y, & \\text{else} \\end{cases}',
      '\\hat{x}',
      '\\vec{v}',
      '\\bar{x}',
      '\\dot{x}',
      '\\tilde{x}',
      '\\overline{AB}',
      '\\underline{x}',
      '\\overbrace{AB}^{x}',
      '\\underbrace{AB}_{x}',
      '\\text{hello world}',
      '\\mathrm{d}x',
      '\\mathbb{R}',
      '\\mathcal{L}',
      '\\mathbf{v}',
      '\\mathfrak{g}',
      '\\binom{n}{k}',
      '\\xrightarrow[sub]{sup}',
      '\\stackrel{a}{=}',
      '\\boxed{x}',
      '\\begin{aligned} a &= b \\\\ c &= d \\end{aligned}',
      'a \\, b \\; c \\quad d \\qquad e',
      '\\alpha+\\beta',
      '\\frac{\\partial f}{\\partial x}',
      '\\sum\\limits_{i=1}^n',
      '\\prod_{i}',
      '\\max_{x}',
      '\\left| x \\right|',
      '\\left. x \\right|',
      '\\begin{array}{cc} a & b \\\\ c & d \\end{array}',
      '\\substack{a\\\\b}',
      '\\color{red}{x}',
      '\\boldsymbol{x}',
      '\\mathsf{A}',
      '\\mathtt{x}',
      '\\begin{vmatrix} a \\end{vmatrix}',
      '\\widehat{ABC}',
      '\\overrightarrow{AB}',
      '\\phantom{x}',
      '\\begin{gathered} a \\\\ b \\end{gathered}',
      '\\sin x',
      '\\left\\langle x \\right\\rangle',
      '\\tilde{\\alpha}',
      'f(x) = \\begin{cases} 1 & x>0 \\\\ 0 & x\\le 0 \\end{cases}'
    ];

for (const t of tests) {
  console.log('##### ' + t);
  try {
    const node = doc.convert(t, { display: true, end: 'math' });
    console.log(visitor.visitTree(node));
  } catch (e) {
    console.log('ERR ' + e.message);
  }
  console.log();
}

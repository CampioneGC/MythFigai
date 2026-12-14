/**
 * 生成一批样本 OOXML，供 Word COM 自动化验证使用。
 * 用法：npx tsx scripts/gen_samples.ts [输出目录]
 */
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { latexToOoxml } from '../src/core/index.ts';

export const SAMPLES: { name: string; tex: string; display?: boolean; number?: string }[] = [
  { name: 'frac', tex: '\\frac{a}{b}' },
  { name: 'frac-nested', tex: '\\frac{1}{1+\\frac{1}{x}}' },
  { name: 'sqrt', tex: '\\sqrt{x^2+y^2}' },
  { name: 'root', tex: '\\sqrt[3]{x+1}' },
  { name: 'supsub', tex: 'x_i^2 + y^{2n}_{k}' },
  { name: 'sum', tex: '\\sum_{i=1}^{n} i^2 = \\frac{n(n+1)(2n+1)}{6}' },
  { name: 'int', tex: '\\int_0^\\infty e^{-x^2}\\,dx = \\frac{\\sqrt{\\pi}}{2}' },
  { name: 'lim', tex: '\\lim_{x \\to 0} \\frac{\\sin x}{x} = 1' },
  { name: 'matrix', tex: 'A=\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}' },
  { name: 'cases', tex: 'f(x)=\\begin{cases} x^2, & x>0 \\\\ 0, & x\\le 0 \\end{cases}' },
  { name: 'aligned', tex: '\\begin{aligned} a &= b+c \\\\ d &= e \\end{aligned}' },
  { name: 'delim', tex: '\\left( \\frac{a}{b} \\right)^{n}' },
  { name: 'delim-bar', tex: '\\left. \\frac{df}{dx} \\right|_{x=0}' },
  { name: 'accents', tex: '\\hat{x}+\\vec{v}+\\tilde{\\alpha}+\\dot{x}+\\bar{y}+\\widehat{ABC}' },
  { name: 'over-under', tex: '\\overline{AB}+\\underline{x}+\\overbrace{a+b}^{n}+\\underbrace{c}_{m}' },
  { name: 'text-style', tex: '\\text{当 } x>0 \\text{ 时},\\quad \\mathrm{d}x,\\ \\mathbb{R},\\ \\mathcal{L},\\ \\mathbf{v}' },
  { name: 'greek-ops', tex: '\\alpha\\beta\\gamma\\Delta\\Omega\\times\\div\\pm\\leq\\geq\\neq\\approx\\to\\infty\\partial\\nabla' },
  { name: 'func', tex: '\\sin^2 x + \\cos x + \\ln x + \\max_{x} f(x)' },
  { name: 'binom', tex: '\\binom{n}{k}=\\frac{n!}{k!(n-k)!}' },
  { name: 'arrow', tex: 'A \\xrightarrow[\\text{下标}]{f} B' },
  { name: 'boxed', tex: '\\boxed{E=mc^2}' },
  { name: 'spacing', tex: 'a\\,b\\;c\\quad d\\qquad e' },
  { name: 'inline', tex: 'E=mc^2', display: false },
  { name: 'numbered', tex: 'E=mc^2', number: '(1)' },
  { name: 'physics', tex: 'i\\hbar\\frac{\\partial}{\\partial t}\\Psi = \\hat{H}\\Psi' },
  { name: 'color', tex: '{\\color{red} x} + {\\color{blue} y}' },
  { name: 'bigmatrix', tex: '\\begin{bmatrix} 1 & 0 & 0 \\\\ 0 & 1 & 0 \\\\ 0 & 0 & 1 \\end{bmatrix}' },
  { name: 'nested', tex: '\\sum_{k=1}^{\\infty}\\frac{1}{k^2}=\\frac{\\pi^2}{6}' },
  { name: 'subscript-heavy', tex: '\\frac{\\partial^2 u}{\\partial x^2}+\\frac{\\partial^2 u}{\\partial y^2}=0' }
];

const outDir = process.argv[2] ?? join(process.cwd(), 'build', 'samples');
mkdirSync(outDir, { recursive: true });

const index: { file: string; name: string; tex: string }[] = [];
for (const s of SAMPLES) {
  const res = latexToOoxml(s.tex, { display: s.display ?? true, number: s.number });
  const file = `${s.name}.xml`;
  writeFileSync(join(outDir, file), res.ooxml, 'utf8');
  index.push({ file, name: s.name, tex: s.tex });
  if (res.warnings.length) console.log(`[warn] ${s.name}: ${res.warnings.join(' | ')}`);
}
writeFileSync(join(outDir, 'index.json'), JSON.stringify(index, null, 2), 'utf8');
console.log(`wrote ${index.length} samples to ${outDir}`);

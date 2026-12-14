/**
 * 生成 OCR 测试用图片的素材：为每个公式生成一份 OOXML。
 * 用法：npx tsx scripts/ocr_fixtures.ts
 */
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { latexToOoxml } from '../src/core/index.ts';

const FORMULAS = [
  'E=mc^2',
  '\\frac{a}{b}',
  '\\sqrt{x^2+y^2}',
  '\\sum_{i=1}^{n} i^2 = \\frac{n(n+1)(2n+1)}{6}',
  '\\int_0^{\\infty} e^{-x^2}\\,dx = \\frac{\\sqrt{\\pi}}{2}',
  '\\lim_{x \\to 0}\\frac{\\sin x}{x}=1',
  'f(x)=\\begin{cases} x^2, & x>0 \\\\ 0, & x\\leq 0 \\end{cases}',
  '\\alpha+\\beta=\\gamma'
];

const outDir = join(process.cwd(), 'build', 'ocr_test');
mkdirSync(outDir, { recursive: true });
FORMULAS.forEach((tex, i) => {
  const { ooxml } = latexToOoxml(tex, { display: true });
  writeFileSync(join(outDir, `f${i}.xml`), ooxml, 'utf8');
});
writeFileSync(join(outDir, 'formulas.json'), JSON.stringify(FORMULAS, null, 2), 'utf8');
console.log(`wrote ${FORMULAS.length} fixtures to ${outDir}`);

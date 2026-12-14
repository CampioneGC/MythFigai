import { describe, expect, it } from 'vitest';
import { extractOmmlLatex, latexToOoxml, latexToPptOmml, ommlToLatex, parseMythTag } from '../src/core/index';
import { parseXml } from '../src/core/xml';

const omml = (tex: string, display = true) => latexToOoxml(tex, { display }).omml;

/** 粗略统计某个标签出现的次数 */
const count = (s: string, tag: string) => s.split(tag).length - 1;

describe('结构映射', () => {
  it('分式 → m:f', () => {
    const x = omml('\\frac{a}{b}');
    expect(x).toContain('<m:f>');
    expect(x).toContain('<m:num>');
    expect(x).toContain('<m:den>');
  });

  it('无分数线分式（\\binom）→ noBar', () => {
    expect(omml('\\binom{n}{k}')).toContain('<m:type m:val="noBar"/>');
  });

  it('根式 → m:rad，n 次根带 m:deg', () => {
    expect(omml('\\sqrt{x}')).toContain('<m:degHide m:val="1"/>');
    const r = omml('\\sqrt[3]{x}');
    expect(r).toContain('<m:deg>');
    expect(r).not.toContain('<m:degHide');
  });

  it('上下标 → sSup / sSub / sSubSup', () => {
    expect(omml('x^2')).toContain('<m:sSup>');
    expect(omml('x_i')).toContain('<m:sSub>');
    expect(omml('x_i^2')).toContain('<m:sSubSup>');
  });

  it('大运算符上下限 → m:nary', () => {
    const x = omml('\\sum_{i=1}^{n} i^2');
    expect(x).toContain('<m:nary>');
    expect(x).toContain('<m:chr m:val="∑"/>');
    expect(x).toContain('<m:limLoc m:val="undOvr"/>');
    // 操作数应该被吞进 m:e，而不是留成空框
    expect(x).toMatch(/<m:e><m:sSup>/);
  });

  it('行内大运算符用 subSup', () => {
    expect(omml('\\int_0^1 f(x)', false)).toContain('<m:limLoc m:val="subSup"/>');
  });

  it('lim → m:func + m:limLow', () => {
    const x = omml('\\lim_{x \\to 0} f(x)');
    expect(x).toContain('<m:func>');
    expect(x).toContain('<m:limLow>');
    expect(x).toContain('<m:t>lim</m:t>');
  });

  it('函数名 → m:func，且竖直排版', () => {
    const x = omml('\\sin x');
    expect(x).toContain('<m:fName>');
    expect(x).toContain('<m:sty m:val="p"/>');
  });

  it('矩阵 → m:m，行列数正确', () => {
    const x = omml('\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}');
    expect(x).toContain('<m:m>');
    expect(count(x, '<m:mr>')).toBe(2);
    expect(count(x, '<m:e>')).toBeGreaterThanOrEqual(4);
    // pmatrix 外面是圆括号定界符
    expect(x).toContain('<m:begChr m:val="("/>');
  });

  it('cases → 左花括号 + 左对齐矩阵', () => {
    const x = omml('\\begin{cases} 1 & x>0 \\\\ 0 & x\\le 0 \\end{cases}');
    expect(x).toContain('<m:begChr m:val="{"/>');
    expect(x).toContain('<m:endChr m:val=""/>');
    expect(x).toContain('<m:mcJc m:val="left"/>');
  });

  it('aligned 保留右/左对齐', () => {
    const x = omml('\\begin{aligned} a &= b \\\\ c &= d \\end{aligned}');
    expect(x).toContain('<m:mcJc m:val="right"/>');
    expect(x).toContain('<m:mcJc m:val="left"/>');
  });

  it('\\left( \\right) → m:d，\\left. \\right| 左侧为空', () => {
    expect(omml('\\left( x \\right)')).toContain('<m:begChr m:val="("/>');
    const bar = omml('\\left. x \\right|');
    expect(bar).toContain('<m:begChr m:val=""/>');
    expect(bar).toContain('<m:endChr m:val="|"/>');
  });

  it('重音 → m:acc，上下划线 → m:bar，大括号 → m:groupChr', () => {
    expect(omml('\\hat{x}')).toContain('<m:chr m:val="̂"/>');
    expect(omml('\\vec{v}')).toContain('<m:chr m:val="⃗"/>');
    expect(omml('\\overline{AB}')).toContain('<m:bar>');
    expect(omml('\\underline{x}')).toContain('<m:pos m:val="bot"/>');
    expect(omml('\\overbrace{AB}')).toContain('<m:groupChr>');
  });

  it('字体：\\mathbb → double-struck，\\mathcal → script', () => {
    expect(omml('\\mathbb{R}')).toContain('<m:scr m:val="double-struck"/>');
    expect(omml('\\mathcal{L}')).toContain('<m:scr m:val="script"/>');
    expect(omml('\\mathbf{v}')).toContain('<m:sty m:val="b"/>');
  });

  it('\\text → 普通文本（m:nor），中文不丢', () => {
    const x = omml('\\text{当 } x>0');
    expect(x).toContain('<m:nor/>');
    expect(x).toContain('当');
  });

  it('\\boxed → m:borderBox', () => {
    expect(omml('\\boxed{x}')).toContain('<m:borderBox>');
  });

  it('颜色 → w:color', () => {
    expect(omml('{\\color{red} x}')).toContain('<w:color w:val="FF0000"/>');
  });
});

describe('OOXML 包装', () => {
  it('生成 flat OPC 包，包含必需的 part', () => {
    const { ooxml } = latexToOoxml('E=mc^2');
    expect(ooxml).toContain('<pkg:package');
    expect(ooxml).toContain('pkg:name="/_rels/.rels"');
    expect(ooxml).toContain('pkg:name="/word/document.xml"');
    expect(ooxml).toContain('<m:oMathPara>');
  });

  it('行内公式不套 oMathPara', () => {
    const { ooxml } = latexToOoxml('E=mc^2', { display: false });
    expect(ooxml).not.toContain('<m:oMathPara>');
    expect(ooxml).toContain('<m:oMath>');
  });

  it('编号公式用三列无边框表格', () => {
    const { ooxml } = latexToOoxml('E=mc^2', { display: true, number: '(1)' });
    expect(ooxml).toContain('<w:tbl>');
    expect(ooxml).toContain('<w:t>(1)</w:t>');
    expect(ooxml).toContain('<w:jc w:val="right"/>');
  });

  it('产物是格式良好的 XML', () => {
    for (const tex of ['\\frac{a}{b}', '\\begin{pmatrix}a&b\\\\c&d\\end{pmatrix}', '\\sum_{i=1}^n i']) {
      const { ooxml } = latexToOoxml(tex);
      expect(() => parseXml(ooxml)).not.toThrow();
    }
  });
});

describe('健壮性', () => {
  it('空输入不炸', () => {
    expect(() => latexToOoxml('')).not.toThrow();
  });

  it('未知命令给出警告但不抛异常', () => {
    const res = latexToOoxml('\\notacommand{x}');
    expect(res.omml.length).toBeGreaterThan(0);
  });

  it('文本里的 & < > 被正确转义', () => {
    const { ooxml } = latexToOoxml('\\text{a & b < c}');
    expect(ooxml).toContain('&amp;');
    expect(ooxml).toContain('&lt;');
  });
});

describe('PowerPoint DrawingML 方言', () => {
  it('使用 a:rPr 而不是 w:rPr，且包含字号与 Cambria Math', () => {
    const { omml } = latexToPptOmml('\\frac{a}{b}', { fontSizePt: 32 });
    expect(omml).not.toContain('<w:');
    expect(omml).toContain('<a:rPr');
    expect(omml).toContain('sz="3200"');
    expect(omml).toContain('<a:latin typeface="Cambria Math"/>');
  });

  it('颜色与粗体映射到 DrawingML srgbClr 与 b="1"', () => {
    const { omml } = latexToPptOmml('{\\color{red}\\mathbf{x}}', { fontSizePt: 24 });
    expect(omml).not.toContain('<w:');
    expect(omml).toContain('<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>');
    expect(omml).toContain('sz="2400"');
  });

  it('默认颜色生效且不覆盖显式 \\color', () => {
    const { omml } = latexToPptOmml('a + {\\color{red} b}', { color: 'FFFFFF' });
    expect(omml).toContain('<a:srgbClr val="FFFFFF"/>');
    expect(omml).toContain('<a:srgbClr val="FF0000"/>');
  });

  it('产物是格式良好的 XML', () => {
    const { omml } = latexToPptOmml('\\sum_{i=1}^n \\frac{x_i}{2} + \\text{中文}');
    expect(() =>
      parseXml(
        `<root xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${omml}</root>`
      )
    ).not.toThrow();
  });
});

describe('OMML → LaTeX 反向解析与点击回读', () => {
  it('默认生成隐藏内容控件标签并可正确解析', () => {
    const { ooxml } = latexToOoxml('\frac{a}{b}', { display: true, number: '(3)' });
    expect(ooxml).toContain('<w:sdt>');
    expect(ooxml).toContain('w15:val="hidden"');
    expect(ooxml).toContain('mythfigai|display|(3)');
    expect(parseMythTag('mythfigai|display|(3)')).toEqual({ mode: 'display', number: '(3)' });
    expect(parseMythTag('mythfigai|inline')).toEqual({ mode: 'inline', number: undefined });
    const unwrapped = latexToOoxml('\frac{a}{b}', { display: true, wrapControl: false });
    expect(unwrapped.ooxml).not.toContain('<w:sdt>');
  });

  it('常见结构往返还原（分式、根式、上下标、求和、矩阵、cases、中文）', () => {
    const cases: [string, string[]][] = [
      ['\frac{-b \pm \sqrt{b^2-4ac}}{2a}', ['\frac', '\pm', '\sqrt', 'b^2']],
      ['\sqrt[3]{x+1}', ['\sqrt[3]']],
      ['\sum_{i=1}^{n} x_i^2', ['\sum', 'i=1', 'n', 'x_i^2']],
      ['\begin{pmatrix} a & b \\ c & d \end{pmatrix}', ['\begin{pmatrix}', 'a & b', 'c & d']],
      ['\begin{cases} 1 & x>0 \\ 0 & x\le 0 \end{cases}', ['\begin{cases}', '\le']],
      ['\text{中文} + \mathbb{R} + \hat{x}', ['\text{中文}', '\mathbb{R}', '\hat{x}']]
    ];
    for (const [src, tokens] of cases) {
      const { ooxml } = latexToOoxml(src, { display: true });
      const extracted = extractOmmlLatex(ooxml);
      expect(extracted).not.toBeNull();
      for (const tok of tokens) {
        expect(extracted!.latex).toContain(tok);
      }
      // 还原后的 LaTeX 再次转换回 OOXML 不抛异常
      expect(() => latexToOoxml(extracted!.latex)).not.toThrow();
    }
  });

  it('能还原 Word 规范化后的 Unicode 数学斜体与负号', () => {
    const wordNormalized =
      '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">' +
      '<m:f><m:num><m:r><m:t>−𝑏±𝛼</m:t></m:r></m:num>' +
      '<m:den><m:r><m:t>2𝑎</m:t></m:r></m:den></m:f></m:oMath>';
    const tex = ommlToLatex(wordNormalized);
    expect(tex).toContain('\frac{-b\pm \alpha}{2a}');
  });
});

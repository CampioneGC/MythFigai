/** 常用符号面板。点击后在光标处插入 LaTeX 片段，`|` 表示插入后光标所在位置。 */

interface Group {
  title: string;
  items: { label: string; tex: string; title?: string }[];
}

const GROUPS: Group[] = [
  {
    title: '结构',
    items: [
      { label: 'a/b', tex: '\\frac{|}{}', title: '分数' },
      { label: '√', tex: '\\sqrt{|}', title: '平方根' },
      { label: 'ⁿ√', tex: '\\sqrt[n]{|}', title: 'n 次根' },
      { label: 'xⁿ', tex: '^{|}', title: '上标' },
      { label: 'xₙ', tex: '_{|}', title: '下标' },
      { label: '∑', tex: '\\sum_{i=1}^{n} |', title: '求和' },
      { label: '∫', tex: '\\int_{0}^{\\infty} |', title: '积分' },
      { label: 'lim', tex: '\\lim_{x \\to 0} |', title: '极限' },
      { label: '( )', tex: '\\left( | \\right)', title: '自动伸缩括号' },
      { label: '[ ]', tex: '\\begin{bmatrix} | \\end{bmatrix}', title: '矩阵' },
      { label: '{ ', tex: '\\begin{cases} | \\end{cases}', title: '分段函数' },
      { label: '对齐', tex: '\\begin{aligned} | \\end{aligned}', title: '多行对齐' }
    ]
  },
  {
    title: '希腊字母',
    items: [
      { label: 'α', tex: '\\alpha ' },
      { label: 'β', tex: '\\beta ' },
      { label: 'γ', tex: '\\gamma ' },
      { label: 'δ', tex: '\\delta ' },
      { label: 'ε', tex: '\\varepsilon ' },
      { label: 'θ', tex: '\\theta ' },
      { label: 'λ', tex: '\\lambda ' },
      { label: 'μ', tex: '\\mu ' },
      { label: 'π', tex: '\\pi ' },
      { label: 'ρ', tex: '\\rho ' },
      { label: 'σ', tex: '\\sigma ' },
      { label: 'φ', tex: '\\varphi ' },
      { label: 'ω', tex: '\\omega ' },
      { label: 'Γ', tex: '\\Gamma ' },
      { label: 'Δ', tex: '\\Delta ' },
      { label: 'Σ', tex: '\\Sigma ' },
      { label: 'Ω', tex: '\\Omega ' }
    ]
  },
  {
    title: '运算与关系',
    items: [
      { label: '±', tex: '\\pm ' },
      { label: '×', tex: '\\times ' },
      { label: '÷', tex: '\\div ' },
      { label: '·', tex: '\\cdot ' },
      { label: '≤', tex: '\\leq ' },
      { label: '≥', tex: '\\geq ' },
      { label: '≠', tex: '\\neq ' },
      { label: '≈', tex: '\\approx ' },
      { label: '≡', tex: '\\equiv ' },
      { label: '∞', tex: '\\infty ' },
      { label: '∂', tex: '\\partial ' },
      { label: '∇', tex: '\\nabla ' },
      { label: '→', tex: '\\to ' },
      { label: '⇒', tex: '\\Rightarrow ' },
      { label: '∈', tex: '\\in ' },
      { label: '⊂', tex: '\\subset ' },
      { label: '∪', tex: '\\cup ' },
      { label: '∩', tex: '\\cap ' },
      { label: '∀', tex: '\\forall ' },
      { label: '∃', tex: '\\exists ' }
    ]
  },
  {
    title: '修饰与字体',
    items: [
      { label: 'x̂', tex: '\\hat{|}', title: '尖帽' },
      { label: '向量', tex: '\\vec{|}', title: '向量箭头' },
      { label: 'x̃', tex: '\\tilde{|}' },
      { label: 'x̄', tex: '\\bar{|}' },
      { label: 'ẋ', tex: '\\dot{|}' },
      { label: '上划线', tex: '\\overline{|}' },
      { label: '下划线', tex: '\\underline{|}' },
      { label: '文本', tex: '\\text{|}' },
      { label: '正体', tex: '\\mathrm{|}' },
      { label: '粗体', tex: '\\mathbf{|}' },
      { label: 'ℝ', tex: '\\mathbb{|}' },
      { label: 'ℒ', tex: '\\mathcal{|}' }
    ]
  }
];

interface Props {
  onInsert: (snippet: string) => void;
}

export default function SymbolPalette({ onInsert }: Props) {
  return (
    <div className="palette">
      {GROUPS.map((g) => (
        <div className="palette-group" key={g.title}>
          <div className="palette-title">{g.title}</div>
          <div className="palette-items">
            {g.items.map((it) => (
              <button
                key={it.label + it.tex}
                type="button"
                className="palette-btn"
                title={it.title ?? it.tex}
                onClick={() => onInsert(it.tex)}
              >
                {it.label}
              </button>
            ))}
          </div>
        </div>
      ))}
    </div>
  );
}

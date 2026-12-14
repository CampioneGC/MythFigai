/**
 * 所见即所得可视化公式编辑器（基于开源 MathLive <math-field>，MIT 协议，100% 本地离线字体）。
 *
 * 用户可以直接用鼠标点击分子/分母/上下标/根号/矩阵单元格进行直观编辑，无需手写 LaTeX；
 * 同时与外部受控 LaTeX 字符串双向同步，方便无缝衔接 OMML 转换与 OCR 识别结果。
 */

import { forwardRef, useEffect, useImperativeHandle, useRef } from 'react';
import { MathfieldElement } from 'mathlive';

let mathliveInitialized = false;
function ensureMathLiveConfigured() {
  if (mathliveInitialized) return;
  mathliveInitialized = true;
  // 使用打包进 dist/mathlive-fonts/ 的本地字体，完全不依赖外网 CDN
  MathfieldElement.fontsDirectory = './mathlive-fonts';
  // 禁用按键音效，避免在安静办公环境发出提示音
  MathfieldElement.soundsDirectory = null;
}

export interface VisualEditorHandle {
  /** 在可视化光标处插入模板（支持 #0 / #@ / #? 占位符） */
  insertTemplate: (template: string) => void;
  focus: () => void;
}

interface Props {
  value: string;
  onChange: (latex: string) => void;
  onSubmit?: (mode: 'display' | 'inline') => void;
  placeholder?: string;
  minHeight?: number;
}

/** 把原 SymbolPalette 的 `|` 光标语法转换为 MathLive 占位符语法 */
export function snippetToMathLiveTemplate(snippet: string): string {
  // 矩阵 / cases / aligned 给一个可直接点填的 2x2 可视化网格
  if (snippet.includes('\\begin{bmatrix}')) return '\\begin{bmatrix}#? & #? \\\\ #? & #?\\end{bmatrix}';
  if (snippet.includes('\\begin{cases}')) return '\\begin{cases}#? & #? \\\\ #? & #?\\end{cases}';
  if (snippet.includes('\\begin{aligned}')) return '\\begin{aligned}#? &= #? \\\\ #? &= #?\\end{aligned}';
  if (snippet === '\\frac{|}{}') return '\\frac{#@}{#?}';
  if (snippet === '\\sqrt[n]{|}') return '\\sqrt[#?]{#@}';
  if (snippet === '\\sum_{i=1}^{n} |') return '\\sum_{#?}^{#?}#@';
  if (snippet === '\\int_{0}^{\\infty} |') return '\\int_{#?}^{#?}#@';
  if (snippet === '\\lim_{x \\to 0} |') return '\\lim_{#? \\to #?}#@';
  if (snippet.includes('|')) {
    return snippet.replace('|', '#@');
  }
  return snippet.trimEnd();
}

/** 把纯文本提示转为安全的 MathLive LaTeX 占位符（避免 ^ / _ 被误解析为上下标） */
function toPlaceholderLatex(text: string): string {
  const escaped = text
    .replace(/\\/g, '\\textbackslash ')
    .replace(/([#$%&_{}])/g, '\\$1')
    .replace(/\^/g, '\\^{}');
  return `\\small\\text{${escaped}}`;
}

const VisualEditor = forwardRef<VisualEditorHandle, Props>(function VisualEditor(
  { value, onChange, onSubmit, placeholder = '直接点击此处编辑公式（如输入 a/b 自动变分式）', minHeight = 76 },
  ref
) {
  const hostRef = useRef<HTMLDivElement>(null);
  const mfRef = useRef<MathfieldElement | null>(null);
  const onChangeRef = useRef(onChange);
  const onSubmitRef = useRef(onSubmit);
  const lastEmittedRef = useRef(value);

  onChangeRef.current = onChange;
  onSubmitRef.current = onSubmit;

  useEffect(() => {
    ensureMathLiveConfigured();
    const container = hostRef.current;
    if (!container) return;

    const mf = new MathfieldElement();
    mf.className = 'visual-mf';
    mf.style.minHeight = `${minHeight}px`;
    mf.mathVirtualKeyboardPolicy = 'manual';
    mf.smartFence = true;
    mf.smartSuperscript = true;
    mf.removeExtraneousParentheses = true;
    mf.setAttribute('placeholder', toPlaceholderLatex(placeholder));
    mf.setValue(value, { silenceNotifications: true });
    lastEmittedRef.current = mf.getValue('latex');

    const handleInput = () => {
      const next = mf.getValue('latex');
      lastEmittedRef.current = next;
      onChangeRef.current(next);
    };

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
        e.preventDefault();
        e.stopPropagation();
        onSubmitRef.current?.(e.shiftKey ? 'inline' : 'display');
      }
    };

    mf.addEventListener('input', handleInput);
    mf.addEventListener('keydown', handleKeyDown, true);

    container.innerHTML = '';
    container.appendChild(mf);
    mfRef.current = mf;

    return () => {
      mf.removeEventListener('input', handleInput);
      mf.removeEventListener('keydown', handleKeyDown, true);
      mf.remove();
      mfRef.current = null;
    };
    // 仅挂载一次 web component，外部 value 变化由下面的 effect 同步
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // 同步外部 value（例如点选文档已有公式、点击历史记录、OCR 识别完成、或在源码区手工改了 LaTeX）
  useEffect(() => {
    const mf = mfRef.current;
    if (!mf) return;
    if (value === lastEmittedRef.current) return;
    const current = mf.getValue('latex');
    if (current !== value) {
      mf.setValue(value, { silenceNotifications: true });
      lastEmittedRef.current = mf.getValue('latex');
    }
  }, [value]);

  useImperativeHandle(
    ref,
    () => ({
      insertTemplate(rawSnippet: string) {
        const mf = mfRef.current;
        if (!mf) return;
        mf.focus();
        const tpl = snippetToMathLiveTemplate(rawSnippet);
        mf.insert(tpl, {
          focus: true,
          feedback: false,
          selectionMode: 'placeholder',
          insertionMode: 'replaceSelection'
        });
        const next = mf.getValue('latex');
        lastEmittedRef.current = next;
        onChangeRef.current(next);
      },
      focus() {
        mfRef.current?.focus();
      }
    }),
    []
  );

  return <div ref={hostRef} className="visual-editor-wrap" />;
});

export default VisualEditor;

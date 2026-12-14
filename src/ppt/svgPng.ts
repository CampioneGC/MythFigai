/**
 * 将 LaTeX 渲染为透明背景高清 PNG（base64，不含 data URL 前缀），
 * 作为 PowerPoint 的「插入高清图片」选项及无 Windows COM 时的兜底方案。
 */

import { mathjax } from 'mathjax-full/js/mathjax.js';
import { TeX } from 'mathjax-full/js/input/tex.js';
import { AllPackages } from 'mathjax-full/js/input/tex/AllPackages.js';
import { SVG } from 'mathjax-full/js/output/svg.js';
import { liteAdaptor } from 'mathjax-full/js/adaptors/liteAdaptor.js';
import { RegisterHTMLHandler } from 'mathjax-full/js/handlers/html.js';

let adaptor: ReturnType<typeof liteAdaptor> | null = null;
let doc: ReturnType<typeof mathjax.document> | null = null;

function ensureSvgDoc() {
  if (adaptor && doc) return { adaptor, doc };
  adaptor = liteAdaptor();
  RegisterHTMLHandler(adaptor);
  const tex = new TeX({ packages: AllPackages.filter((p) => p !== 'bussproofs') });
  const svg = new SVG({ fontCache: 'none' });
  doc = mathjax.document('', { InputJax: tex, OutputJax: svg });
  return { adaptor, doc };
}

export interface RenderPngOptions {
  display?: boolean;
  /** 字号（pt），用于推算合适的像素尺寸 */
  fontSizePt?: number;
  /** 文字颜色（6 位十六进制，不带 #；留空默认黑色） */
  color?: string;
}

export interface RenderedPng {
  /** 纯 base64（可直接交给 Office.CoercionType.Image） */
  base64: string;
  /** 建议在 PPT 里的宽度（pt） */
  widthPt: number;
  /** 建议在 PPT 里的高度（pt） */
  heightPt: number;
}

export async function renderLatexToPng(tex: string, opts: RenderPngOptions = {}): Promise<RenderedPng> {
  const { adaptor: adp, doc: d } = ensureSvgDoc();
  const display = opts.display !== false;
  const fontSizePt = Math.max(10, Math.min(120, opts.fontSizePt ?? 28));
  const color = opts.color ? `#${opts.color.replace(/^#/, '')}` : '#000000';

  const node = d.convert(tex.trim(), { display });
  const rawHtml = adp.innerHTML(node);
  const svgMatch = rawHtml.match(/<svg[\s\S]*<\/svg>/i);
  if (!svgMatch) {
    throw new Error('未能生成公式 SVG');
  }

  let svgStr = svgMatch[0];
  if (!/xmlns=/.test(svgStr)) {
    svgStr = svgStr.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
  }
  // 将 currentColor 替换为明确颜色，保证 Image() 离屏光栅化时生效
  svgStr = svgStr.replace(/currentColor/g, color);

  // 解析 MathJax 给出的 ex 尺寸（1ex ≈ 0.5em）
  const wEx = parseFloat(/width="([\d.]+)ex"/.exec(svgStr)?.[1] ?? '8');
  const hEx = parseFloat(/height="([\d.]+)ex"/.exec(svgStr)?.[1] ?? '2.5');
  const widthPt = Math.max(16, wEx * fontSizePt * 0.5);
  const heightPt = Math.max(12, hEx * fontSizePt * 0.5);

  // 4x 超采样（约 384 DPI），确保放大投影依然锐利
  const pxPerPt = 4;
  const padPx = Math.round(4 * pxPerPt);
  const drawW = Math.max(16, Math.round(widthPt * pxPerPt));
  const drawH = Math.max(12, Math.round(heightPt * pxPerPt));

  // 把 SVG 的 width/height 改成明确像素，避免 WebView2 按默认 300x150 缩放
  const sizedSvg = svgStr
    .replace(/width="[^"]+"/, `width="${drawW}"`)
    .replace(/height="[^"]+"/, `height="${drawH}"`);

  const blob = new Blob([sizedSvg], { type: 'image/svg+xml;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error('SVG 光栅化失败'));
      el.src = url;
    });

    const canvas = document.createElement('canvas');
    canvas.width = drawW + padPx * 2;
    canvas.height = drawH + padPx * 2;
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('无法创建 Canvas 2D 上下文');
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(img, padPx, padPx, drawW, drawH);

    const dataUrl = canvas.toDataURL('image/png');
    const base64 = dataUrl.split(',', 2)[1] ?? '';
    return {
      base64,
      widthPt: Math.round(widthPt + 8),
      heightPt: Math.round(heightPt + 8)
    };
  } finally {
    URL.revokeObjectURL(url);
  }
}

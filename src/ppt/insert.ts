/**
 * 把公式插进 PowerPoint 幻灯片，并支持点击已有公式自动回读与原位替换。
 *
 * 两种模式：
 *   1. 原生公式（默认）：经本地服务生成 DrawingML OMML（<a14:m><m:oMath>），
 *      通过 PowerPoint COM 粘贴为 PPT 原生可编辑公式对象并写入不可见标签；
 *   2. 高清透明图片：客户端 MathJax SVG → 4x 高清 PNG → 插入幻灯片并写入不可见标签，
 *      再次点击图片公式同样可自动回读进可视化编辑器并原位替换。
 */

import {
  getSelectedPptEquation,
  insertPptNative,
  replaceSelectedPptImage,
  tagSelectedPptShape,
  type PptSelectedEquation
} from '../api';
import { latexToPptOmml } from '../core';
import type { Settings } from '../settings';
import type { InsertMode, InsertOutcome } from '../word/insert';

export async function insertPptEquation(
  tex: string,
  mode: InsertMode,
  settings: Settings,
  number?: string,
  replaceSelected = false
): Promise<InsertOutcome & { placed: 'slide' | 'text'; replaced?: boolean }> {
  const display = mode === 'display';
  const color = settings.pptColor || undefined;
  const converted = latexToPptOmml(tex, {
    display,
    fontSizePt: settings.pptFontSize,
    color
  });

  const res = await insertPptNative(
    {
      ommlInner: converted.ommlInner,
      display,
      fontSizePt: settings.pptFontSize,
      color,
      number,
      tex,
      replaceSelected
    },
    settings
  );

  return {
    placed: res.placed,
    replaced: res.replaced,
    warnings: [...converted.warnings, ...(res.warnings ?? [])]
  };
}

export async function insertPptImage(
  tex: string,
  settings: Settings,
  replaceSelected = false
): Promise<{ replaced?: boolean }> {
  const { renderLatexToPng } = await import('./svgPng');
  const rendered = await renderLatexToPng(tex, {
    display: true,
    fontSizePt: settings.pptFontSize,
    color: settings.pptColor || undefined
  });

  if (replaceSelected) {
    try {
      const res = await replaceSelectedPptImage(
        {
          base64Png: rendered.base64,
          widthPt: rendered.widthPt,
          heightPt: rendered.heightPt,
          tex,
          fontSizePt: settings.pptFontSize,
          color: settings.pptColor || undefined
        },
        settings
      );
      return { replaced: res.replaced };
    } catch {
      // 回退到 Office.js 插入
    }
  }

  await new Promise<void>((resolve, reject) => {
    Office.context.document.setSelectedDataAsync(
      rendered.base64,
      {
        coercionType: Office.CoercionType.Image,
        imageWidth: rendered.widthPt,
        imageHeight: rendered.heightPt
      },
      (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
        else reject(new Error(result.error?.message || 'PowerPoint 拒绝了图片插入'));
      }
    );
  });

  // 给刚插入的图片补写隐藏标签，便于再次点击修改
  await tagSelectedPptShape(
    {
      tex,
      mode: 'image',
      fontSizePt: settings.pptFontSize,
      color: settings.pptColor || undefined
    },
    settings
  );

  return { replaced: false };
}

/** 读取 PowerPoint 当前选中的 MythFigai 公式（带标签的原生公式框或公式图片） */
export async function readSelectedPptEquation(settings: Settings): Promise<PptSelectedEquation | null> {
  const res = await getSelectedPptEquation(settings);
  return res.found && res.tex ? res : null;
}

/** 读取 PowerPoint 当前选中的文本（若选中了公式则优先返回公式 LaTeX） */
export async function getPptSelectionText(settings?: Settings): Promise<string> {
  if (settings) {
    const eq = await readSelectedPptEquation(settings);
    if (eq?.tex) return eq.tex;
  }
  return new Promise<string>((resolve, reject) => {
    Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(typeof result.value === 'string' ? result.value : String(result.value ?? ''));
      } else {
        reject(new Error(result.error?.message || '无法读取 PowerPoint 选区'));
      }
    });
  });
}

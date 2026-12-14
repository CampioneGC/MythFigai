/** 与本地 OCR 服务通信。 */

import type { Settings } from './settings';

export interface OcrResult {
  latex: string;
  elapsed: number;
  engine: string;
}

export interface HealthInfo {
  ok: boolean;
  localReady: boolean;
  localError?: string | null;
  engines: string[];
  pptNative?: boolean;
  version: string;
}

export interface PptInsertResult {
  ok: boolean;
  placed: 'slide' | 'text';
  replaced?: boolean;
  warnings?: string[];
}

export interface PptSelectedEquation {
  found: boolean;
  tex?: string;
  mode?: 'display' | 'inline' | 'image';
  fontSizePt?: number;
  color?: string;
  number?: string;
  shapeName?: string;
  isImage?: boolean;
}

function baseUrl(settings: Settings): string {
  const custom = settings.serverUrl.trim();
  if (custom) return custom.replace(/\/+$/, '');
  return window.location.origin;
}

async function readError(resp: Response): Promise<string> {
  try {
    const data = await resp.json();
    return data.error || `HTTP ${resp.status}`;
  } catch {
    return `HTTP ${resp.status}`;
  }
}

export async function checkHealth(settings: Settings): Promise<HealthInfo> {
  const resp = await fetch(`${baseUrl(settings)}/api/health`, { method: 'GET' });
  if (!resp.ok) throw new Error(await readError(resp));
  return resp.json();
}

export async function ocrImage(dataUrl: string, settings: Settings): Promise<OcrResult> {
  const resp = await fetch(`${baseUrl(settings)}/api/ocr`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      image: dataUrl,
      engine: settings.engine,
      openai: settings.openai,
      mathpix: settings.mathpix
    })
  });
  if (!resp.ok) throw new Error(await readError(resp));
  return resp.json();
}

export async function insertPptNative(
  payload: {
    ommlInner: string;
    display: boolean;
    fontSizePt: number;
    color?: string;
    number?: string;
    tex?: string;
    replaceSelected?: boolean;
  },
  settings: Settings
): Promise<PptInsertResult> {
  const resp = await fetch(`${baseUrl(settings)}/api/ppt/insert`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload)
  });
  if (!resp.ok) throw new Error(await readError(resp));
  return resp.json();
}

export async function getSelectedPptEquation(settings: Settings): Promise<PptSelectedEquation> {
  try {
    const resp = await fetch(`${baseUrl(settings)}/api/ppt/selected`, { method: 'GET' });
    if (!resp.ok) return { found: false };
    return await resp.json();
  } catch {
    return { found: false };
  }
}

export async function tagSelectedPptShape(
  payload: { tex: string; mode: string; fontSizePt: number; color?: string },
  settings: Settings
): Promise<void> {
  try {
    await fetch(`${baseUrl(settings)}/api/ppt/tag-selected`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });
  } catch {
    /* 非 Windows 或服务不支持时静默忽略 */
  }
}

export async function replaceSelectedPptImage(
  payload: {
    base64Png: string;
    widthPt: number;
    heightPt: number;
    tex: string;
    fontSizePt: number;
    color?: string;
  },
  settings: Settings
): Promise<{ ok: boolean; replaced?: boolean }> {
  const resp = await fetch(`${baseUrl(settings)}/api/ppt/replace-image`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload)
  });
  if (!resp.ok) throw new Error(await readError(resp));
  return resp.json();
}

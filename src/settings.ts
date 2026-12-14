/** 插件设置，持久化在任务窗格的 localStorage 里。 */

export type OcrEngine = 'local' | 'openai' | 'mathpix';
export type NumberFormat = 'paren' | 'paren-cn' | 'plain';

export interface Settings {
  engine: OcrEngine;
  openai: { baseUrl: string; apiKey: string; model: string };
  mathpix: { appId: string; appKey: string };
  /** 插入时是否自动编号 */
  autoNumber: boolean;
  numberFormat: NumberFormat;
  /** 下一个编号 */
  nextNumber: number;
  /** PPT 默认字号（pt） */
  pptFontSize: number;
  /** PPT 默认颜色（6 位十六进制，不带 #；留空表示跟随幻灯片主题色） */
  pptColor: string;
  /** 后端地址，留空表示与页面同源 */
  serverUrl: string;
}

const KEY = 'mythfigai.settings.v1';
const LEGACY_KEY = 'mythtype.settings.v1';

export const DEFAULT_SETTINGS: Settings = {
  engine: 'local',
  openai: { baseUrl: 'https://api.siliconflow.cn/v1', apiKey: '', model: 'Qwen/Qwen2.5-VL-72B-Instruct' },
  mathpix: { appId: '', appKey: '' },
  autoNumber: false,
  numberFormat: 'paren',
  nextNumber: 1,
  pptFontSize: 28,
  pptColor: '',
  serverUrl: ''
};

export function loadSettings(): Settings {
  try {
    const raw = localStorage.getItem(KEY) ?? localStorage.getItem(LEGACY_KEY);
    if (!raw) return { ...DEFAULT_SETTINGS };
    const parsed = JSON.parse(raw) as Partial<Settings>;
    return {
      ...DEFAULT_SETTINGS,
      ...parsed,
      openai: { ...DEFAULT_SETTINGS.openai, ...(parsed.openai ?? {}) },
      mathpix: { ...DEFAULT_SETTINGS.mathpix, ...(parsed.mathpix ?? {}) }
    };
  } catch {
    return { ...DEFAULT_SETTINGS };
  }
}

export function saveSettings(s: Settings): void {
  try {
    localStorage.setItem(KEY, JSON.stringify(s));
  } catch {
    /* 隐私模式下 localStorage 可能不可用，忽略 */
  }
}

export function formatNumber(n: number, fmt: NumberFormat): string {
  switch (fmt) {
    case 'paren-cn':
      return `（${n}）`;
    case 'plain':
      return `${n}`;
    default:
      return `(${n})`;
  }
}

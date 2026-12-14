import { useEffect, useState } from 'react';

export type OfficeHost = 'word' | 'powerpoint' | 'unknown';

export interface OfficeHostState {
  ready: boolean;
  host: OfficeHost;
}

function previewHostHint(): OfficeHost {
  try {
    const h = new URLSearchParams(window.location.search).get('host')?.toLowerCase();
    if (h === 'ppt' || h === 'powerpoint') return 'powerpoint';
    if (h === 'word') return 'word';
  } catch {
    /* ignore */
  }
  return 'unknown';
}

/** 检测 Office 宿主是否就绪（支持 Word 与 PowerPoint，同时兼容普通浏览器预览）。 */
export function useOfficeHost(): OfficeHostState {
  const [state, setState] = useState<OfficeHostState>(() => ({
    ready: false,
    host: previewHostHint()
  }));

  useEffect(() => {
    let cancelled = false;
    let timer: number | undefined;
    let tries = 0;

    const tryInit = () => {
      if (cancelled) return;
      const office = (window as unknown as { Office?: typeof Office }).Office;
      if (office?.onReady) {
        office.onReady((info) => {
          if (cancelled) return;
          const rawHost = info?.host;
          let host: OfficeHost = 'unknown';
          if (rawHost === office.HostType?.Word || String(rawHost).toLowerCase() === 'word') {
            host = 'word';
          } else if (
            rawHost === office.HostType?.PowerPoint ||
            String(rawHost).toLowerCase() === 'powerpoint'
          ) {
            host = 'powerpoint';
          }
          if (host !== 'unknown') {
            setState({ ready: true, host });
          } else {
            setState({ ready: false, host: previewHostHint() });
          }
        });
        return;
      }
      if (tries++ < 40) timer = window.setTimeout(tryInit, 250);
    };

    tryInit();
    return () => {
      cancelled = true;
      if (timer) window.clearTimeout(timer);
    };
  }, []);

  return state;
}

export function useOfficeReady(): boolean {
  return useOfficeHost().ready;
}

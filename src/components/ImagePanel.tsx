import { useCallback, useEffect, useRef, useState } from 'react';
import { ocrImage } from '../api';
import type { Settings } from '../settings';
import type { OfficeHost } from '../useOfficeReady';
import VisualEditor, { type VisualEditorHandle } from './VisualEditor';

interface Props {
  settings: Settings;
  host?: OfficeHost;
  onInsert: (tex: string, mode: 'display' | 'inline') => void;
  onInsertImage?: (tex: string) => void;
  onStatus: (msg: string, kind?: 'ok' | 'err' | 'info') => void;
}

export default function ImagePanel({ settings, host, onInsert, onInsertImage, onStatus }: Props) {
  const isPpt = host === 'powerpoint';
  const [dataUrl, setDataUrl] = useState('');
  const [latex, setLatex] = useState('');
  const [showRaw, setShowRaw] = useState(false);
  const [busy, setBusy] = useState(false);
  const [elapsed, setElapsed] = useState<number | null>(null);
  const fileRef = useRef<HTMLInputElement>(null);
  const dropRef = useRef<HTMLDivElement>(null);
  const visualRef = useRef<VisualEditorHandle>(null);

  const recognize = useCallback(
    async (url: string) => {
      setBusy(true);
      setElapsed(null);
      onStatus('正在识别图片中的公式…', 'info');
      try {
        const res = await ocrImage(url, settings);
        setLatex(res.latex);
        setElapsed(res.elapsed);
        onStatus(`识别完成（${res.elapsed.toFixed(2)} 秒），可直接点击公式任意位置修改后再插入`, 'ok');
      } catch (e) {
        onStatus(e instanceof Error ? e.message : String(e), 'err');
      } finally {
        setBusy(false);
      }
    },
    [settings, onStatus]
  );

  const takeFile = useCallback(
    (file: File) => {
      if (!file.type.startsWith('image/')) {
        onStatus('请选择图片文件', 'err');
        return;
      }
      const reader = new FileReader();
      reader.onload = () => {
        const url = String(reader.result);
        setDataUrl(url);
        void recognize(url);
      };
      reader.readAsDataURL(file);
    },
    [recognize, onStatus]
  );

  // 支持直接 Ctrl+V 粘贴截图
  useEffect(() => {
    const onPaste = (e: ClipboardEvent) => {
      const items = e.clipboardData?.items;
      if (!items) return;
      for (const item of Array.from(items)) {
        if (item.type.startsWith('image/')) {
          const file = item.getAsFile();
          if (file) {
            e.preventDefault();
            takeFile(file);
            return;
          }
        }
      }
    };
    window.addEventListener('paste', onPaste);
    return () => window.removeEventListener('paste', onPaste);
  }, [takeFile]);

  const engineName =
    settings.engine === 'local' ? '本地离线模型' : settings.engine === 'openai' ? '视觉大模型' : 'Mathpix';

  return (
    <div className="panel">
      <div
        ref={dropRef}
        className={`dropzone${busy ? ' busy' : ''}`}
        onDragOver={(e) => e.preventDefault()}
        onDrop={(e) => {
          e.preventDefault();
          const file = e.dataTransfer.files?.[0];
          if (file) takeFile(file);
        }}
        onClick={() => fileRef.current?.click()}
      >
        <input
          ref={fileRef}
          type="file"
          accept="image/*"
          hidden
          onChange={(e) => {
            const file = e.target.files?.[0];
            if (file) takeFile(file);
            e.target.value = '';
          }}
        />
        {dataUrl ? (
          <img className="shot" src={dataUrl} alt="待识别的公式图片" />
        ) : (
          <div className="drop-hint">
            <img className="drop-logo" src="./icons/mythfigai-80.png" alt="" />
            <div>把公式图片拖到这里</div>
            <div className="muted">或点击选择文件，也可以直接 Ctrl+V 粘贴截图</div>
          </div>
        )}
      </div>

      <div className="row between">
        <span className="muted">识别引擎：{engineName}</span>
        <div className="row gap">
          {dataUrl && (
            <button type="button" className="btn ghost" disabled={busy} onClick={() => void recognize(dataUrl)}>
              重新识别
            </button>
          )}
          {dataUrl && (
            <button
              type="button"
              className="btn ghost"
              onClick={() => {
                setDataUrl('');
                setLatex('');
                setElapsed(null);
              }}
            >
              清空
            </button>
          )}
        </div>
      </div>

      {busy && <div className="busy-bar" />}

      <div className="row between">
        <span className="field-label">
          识别结果（直接点击公式即可修改）
          {elapsed !== null && <span className="muted"> · {elapsed.toFixed(2)}s</span>}
        </span>
        <button type="button" className="link" onClick={() => setShowRaw((v) => !v)}>
          {showRaw ? '收起源码 ▾' : 'LaTeX 源码 ▸'}
        </button>
      </div>

      <VisualEditor
        ref={visualRef}
        value={latex}
        onChange={setLatex}
        onSubmit={(m) => onInsert(latex, m)}
        placeholder="识别完成后会显示在这里，可直接点击分子/分母/符号修改"
        minHeight={72}
      />

      {showRaw && (
        <textarea
          className="editor"
          rows={3}
          spellCheck={false}
          placeholder="LaTeX 源码"
          value={latex}
          onChange={(e) => setLatex(e.target.value)}
        />
      )}

      <div className="row gap wrap">
        <button
          type="button"
          className="btn primary"
          disabled={!latex.trim()}
          onClick={() => onInsert(latex, 'display')}
        >
          {isPpt ? '插入公式' : '插入独立公式'}
        </button>
        <button
          type="button"
          className="btn"
          disabled={!latex.trim()}
          onClick={() => onInsert(latex, 'inline')}
        >
          插入行内
        </button>
        {isPpt && onInsertImage && (
          <button
            type="button"
            className="btn"
            disabled={!latex.trim()}
            onClick={() => onInsertImage(latex)}
          >
            插高清图
          </button>
        )}
      </div>

      <p className="hint">
        提示：插入后不仅可在 {isPpt ? 'PowerPoint' : 'Word'} 中直接双击编辑，再次点击该公式时也会自动回读到「公式编辑」页供可视化修改。
      </p>
    </div>
  );
}

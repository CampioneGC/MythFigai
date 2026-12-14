import { useCallback, useEffect, useRef, useState } from 'react';
import ImagePanel from './components/ImagePanel';
import SettingsPanel from './components/SettingsPanel';
import SymbolPalette from './components/SymbolPalette';
import VisualEditor, { type VisualEditorHandle } from './components/VisualEditor';
import { latexToOoxml } from './core';
import {
  getPptSelectionText,
  insertPptEquation,
  insertPptImage,
  readSelectedPptEquation
} from './ppt/insert';
import { formatNumber, loadSettings, saveSettings, type Settings } from './settings';
import { useOfficeHost } from './useOfficeReady';
import {
  getSelectionText,
  insertEquation,
  readSelectedWordEquation,
  updateSelectedWordEquation,
  type InsertMode
} from './word/insert';

type Tab = 'latex' | 'image' | 'settings';
type StatusKind = 'ok' | 'err' | 'info';

interface HistoryItem {
  tex: string;
  at: number;
}

interface EditingTarget {
  host: 'word' | 'powerpoint';
  mode: InsertMode;
  number?: string;
  isImage?: boolean;
}

const HISTORY_KEY = 'mythfigai.history.v1';
const LEGACY_HISTORY_KEY = 'mythtype.history.v1';
const HISTORY_MAX = 30;

function loadHistory(): HistoryItem[] {
  try {
    const raw = localStorage.getItem(HISTORY_KEY) ?? localStorage.getItem(LEGACY_HISTORY_KEY);
    return raw ? (JSON.parse(raw) as HistoryItem[]) : [];
  } catch {
    return [];
  }
}

function saveHistory(items: HistoryItem[]) {
  try {
    localStorage.setItem(HISTORY_KEY, JSON.stringify(items));
  } catch {
    /* ignore */
  }
}

export default function App() {
  const { ready: officeReady, host } = useOfficeHost();
  const isPpt = host === 'powerpoint';
  const hostLabel = isPpt ? 'PowerPoint' : 'Word';
  const [tab, setTab] = useState<Tab>(() => {
    const h = window.location.hash.replace('#', '');
    return h === 'image' || h === 'settings' ? h : 'latex';
  });
  const [tex, setTex] = useState(
    () => new URLSearchParams(window.location.search).get('tex') ?? ''
  );
  const [showLatexSource, setShowLatexSource] = useState(false);
  const [editing, setEditing] = useState<EditingTarget | null>(null);
  const [settings, setSettings] = useState<Settings>(() => loadSettings());
  const [history, setHistory] = useState<HistoryItem[]>(() => loadHistory());
  const [status, setStatus] = useState<{ msg: string; kind: StatusKind }>({
    msg: '点击公式框直接编辑，或点击文档中已有公式自动回读修改',
    kind: 'info'
  });
  const [busy, setBusy] = useState(false);
  const visualRef = useRef<VisualEditorHandle>(null);
  const sourceRef = useRef<HTMLTextAreaElement>(null);
  const busyRef = useRef(false);
  const settingsRef = useRef(settings);
  const skipNextSyncUntilRef = useRef(0);

  busyRef.current = busy;
  settingsRef.current = settings;

  const setStatusMsg = useCallback((msg: string, kind: StatusKind = 'info') => {
    setStatus({ msg, kind });
  }, []);

  useEffect(() => saveSettings(settings), [settings]);
  useEffect(() => saveHistory(history), [history]);

  const pushHistory = useCallback((value: string) => {
    const v = value.trim();
    if (!v) return;
    setHistory((prev) => {
      const next = [{ tex: v, at: Date.now() }, ...prev.filter((h) => h.tex !== v)];
      return next.slice(0, HISTORY_MAX);
    });
  }, []);

  /** 检测当前 Word / PPT 选区是否位于公式上；若是则自动加载到可视化编辑器进入原位编辑模式 */
  const syncFromSelection = useCallback(
    async (silentIfNone: boolean) => {
      if (!officeReady || busyRef.current) return;
      if (silentIfNone && Date.now() < skipNextSyncUntilRef.current) return;

      if (isPpt) {
        const eq = await readSelectedPptEquation(settingsRef.current);
        if (eq?.tex) {
          setTex(eq.tex);
          setEditing({
            host: 'powerpoint',
            mode: eq.mode === 'inline' ? 'inline' : 'display',
            number: eq.number || undefined,
            isImage: Boolean(eq.isImage || eq.mode === 'image')
          });
          setSettings((prev) => ({
            ...prev,
            pptFontSize: eq.fontSizePt && eq.fontSizePt >= 8 ? eq.fontSizePt : prev.pptFontSize,
            pptColor: eq.color ?? prev.pptColor
          }));
          setTab('latex');
          setStatusMsg('已自动读取选中的 PPT 公式，直接点选修改后点击「更新此公式」即可原位替换', 'ok');
          return;
        }
        if (silentIfNone) {
          setEditing((prev) => (prev ? null : prev));
        }
        return;
      }

      const eq = await readSelectedWordEquation();
      if (eq?.latex) {
        setTex(eq.latex);
        setEditing({
          host: 'word',
          mode: eq.mode,
          number: eq.number
        });
        setTab('latex');
        setStatusMsg('已自动读取选中的 Word 公式，直接点选修改后点击「更新此公式」即可原位替换', 'ok');
        return;
      }
      if (silentIfNone) {
        setEditing((prev) => (prev ? null : prev));
      }
    },
    [officeReady, isPpt, setStatusMsg]
  );

  // 监听 Word / PowerPoint 的选区变化事件：点击文档/幻灯片里的公式即自动回读到编辑器
  useEffect(() => {
    if (!officeReady) return;
    const doc = (window as unknown as { Office?: typeof Office }).Office?.context?.document;
    const eventType = (window as unknown as { Office?: typeof Office }).Office?.EventType?.DocumentSelectionChanged;
    if (!doc?.addHandlerAsync || !eventType) return;

    let debounceTimer: number | undefined;
    const handler = () => {
      if (debounceTimer) window.clearTimeout(debounceTimer);
      debounceTimer = window.setTimeout(() => {
        void syncFromSelection(true);
      }, 240);
    };

    doc.addHandlerAsync(eventType, handler);
    return () => {
      if (debounceTimer) window.clearTimeout(debounceTimer);
      try {
        doc.removeHandlerAsync(eventType, { handler });
      } catch {
        /* ignore */
      }
    };
  }, [officeReady, syncFromSelection]);

  const insert = useCallback(
    async (value: string, mode: InsertMode, forceNew = false) => {
      if (!value.trim()) {
        setStatusMsg('请先输入或编辑公式', 'err');
        return;
      }
      if (!officeReady) {
        setStatusMsg('尚未连接到 Word / PowerPoint，请在 Office 任务窗格中打开本插件', 'err');
        return;
      }
      const isUpdating = Boolean(editing && !forceNew);
      setBusy(true);
      skipNextSyncUntilRef.current = Date.now() + 1200;
      try {
        if (isPpt) {
          if (isUpdating && editing?.isImage) {
            await insertPptImage(value, settings, true);
            pushHistory(value);
            setStatusMsg('已原位更新 PPT 高清公式图片', 'ok');
            return;
          }

          const targetMode: InsertMode = isUpdating && editing ? editing.mode : mode;
          const useNumber =
            isUpdating && editing
              ? Boolean(editing.number)
              : targetMode === 'display' && settings.autoNumber;
          const number = isUpdating && editing?.number
            ? editing.number
            : useNumber
              ? formatNumber(settings.nextNumber, settings.numberFormat)
              : undefined;

          const outcome = await insertPptEquation(value, targetMode, settings, number, isUpdating);
          pushHistory(value);
          if (!isUpdating && useNumber) {
            setSettings((s) => ({ ...s, nextNumber: s.nextNumber + 1 }));
          }

          if (outcome.warnings.length) {
            setStatusMsg(`已插入，提示：${outcome.warnings.join('；')}`, 'info');
          } else if (outcome.replaced) {
            setStatusMsg(`已原位更新 PPT 原生公式${number ? ` ${number}` : ''}`, 'ok');
          } else {
            const loc = outcome.placed === 'text' ? '文本框光标处' : '当前幻灯片';
            setStatusMsg(`已插入 PPT 原生公式到${loc}${number ? ` ${number}` : ''}`, 'ok');
          }
          return;
        }

        // ---------- Word ----------
        const targetMode: InsertMode = isUpdating && editing ? editing.mode : mode;
        const useNumber =
          isUpdating && editing
            ? Boolean(editing.number)
            : targetMode === 'display' && settings.autoNumber;
        const number = isUpdating && editing?.number
          ? editing.number
          : useNumber
            ? formatNumber(settings.nextNumber, settings.numberFormat)
            : undefined;

        const wrapped = latexToOoxml(value, { display: targetMode === 'display', number, wrapControl: true });

        if (isUpdating) {
          const unwrapped = latexToOoxml(value, {
            display: targetMode === 'display',
            number,
            wrapControl: false
          });
          const outcome = await updateSelectedWordEquation(unwrapped.ooxml, wrapped.ooxml, targetMode, number);
          pushHistory(value);
          const warn = [...wrapped.warnings, ...outcome.warnings];
          if (warn.length) setStatusMsg(`已更新，提示：${warn.join('；')}`, 'info');
          else setStatusMsg(`已原位更新 Word 原生公式${number ? ` ${number}` : ''}`, 'ok');
          return;
        }

        const outcome = await insertEquation(wrapped.ooxml, targetMode);
        pushHistory(value);
        if (useNumber) setSettings((s) => ({ ...s, nextNumber: s.nextNumber + 1 }));

        const warn = [...wrapped.warnings, ...outcome.warnings];
        if (warn.length) setStatusMsg(`已插入，但有提示：${warn.join('；')}`, 'err');
        else setStatusMsg(`已插入${targetMode === 'display' ? '独立公式' : '行内公式'}${number ? ` ${number}` : ''}`, 'ok');
      } catch (e) {
        const msg = e instanceof Error ? e.message : String(e);
        setStatusMsg(isPpt ? `原生插入失败（可改点「插高清图」）：${msg}` : `插入失败：${msg}`, 'err');
      } finally {
        setBusy(false);
        skipNextSyncUntilRef.current = Date.now() + 900;
      }
    },
    [officeReady, isPpt, editing, settings, pushHistory, setStatusMsg]
  );

  const insertImage = useCallback(
    async (value: string, forceNew = false) => {
      if (!value.trim()) {
        setStatusMsg('请先输入或编辑公式', 'err');
        return;
      }
      if (!officeReady) {
        setStatusMsg('尚未连接到 PowerPoint，请在任务窗格中打开本插件', 'err');
        return;
      }
      const isUpdating = Boolean(editing && !forceNew);
      setBusy(true);
      skipNextSyncUntilRef.current = Date.now() + 1200;
      try {
        const res = await insertPptImage(value, settings, isUpdating);
        pushHistory(value);
        setStatusMsg(res.replaced ? '已原位更新高清公式图片' : '已插入高清透明公式图片（再次点击可回读修改）', 'ok');
      } catch (e) {
        setStatusMsg(`插入图片失败：${e instanceof Error ? e.message : String(e)}`, 'err');
      } finally {
        setBusy(false);
        skipNextSyncUntilRef.current = Date.now() + 900;
      }
    },
    [officeReady, editing, settings, pushHistory, setStatusMsg]
  );

  /** 在光标处插入符号/模板：优先插入到可视化公式编辑器，若源码框有焦点则插入源码框 */
  const insertSnippet = useCallback(
    (snippet: string) => {
      const el = sourceRef.current;
      if (showLatexSource && el && document.activeElement === el) {
        const caret = snippet.indexOf('|');
        const text = snippet.replace('|', '');
        const start = el.selectionStart ?? tex.length;
        const end = el.selectionEnd ?? tex.length;
        const next = tex.slice(0, start) + text + tex.slice(end);
        setTex(next);
        requestAnimationFrame(() => {
          el.focus();
          const pos = start + (caret === -1 ? text.length : caret);
          el.setSelectionRange(pos, pos);
        });
        return;
      }
      visualRef.current?.insertTemplate(snippet);
    },
    [showLatexSource, tex]
  );

  const loadSelection = useCallback(async () => {
    if (!officeReady) {
      setStatusMsg(`请在 ${hostLabel} 中使用`, 'err');
      return;
    }
    try {
      // 优先尝试作为已有公式回读（进入原位更新模式）
      if (isPpt) {
        const eq = await readSelectedPptEquation(settings);
        if (eq?.tex) {
          setTex(eq.tex);
          setEditing({
            host: 'powerpoint',
            mode: eq.mode === 'inline' ? 'inline' : 'display',
            number: eq.number || undefined,
            isImage: Boolean(eq.isImage || eq.mode === 'image')
          });
          setStatusMsg('已读取选中的 PPT 公式，直接点击下方可视化框修改后点「更新此公式」', 'ok');
          return;
        }
      } else {
        const eq = await readSelectedWordEquation();
        if (eq?.latex) {
          setTex(eq.latex);
          setEditing({ host: 'word', mode: eq.mode, number: eq.number });
          setStatusMsg('已读取选中的 Word 公式，直接点击下方可视化框修改后点「更新此公式」', 'ok');
          return;
        }
      }

      // 退回到读取选中的纯文本（例如选中了一段 LaTeX 原文）
      const text = isPpt ? await getPptSelectionText(settings) : await getSelectionText();
      if (!text.trim()) {
        setStatusMsg(`${hostLabel} 里没有选中公式或文字`, 'err');
        return;
      }
      setEditing(null);
      setTex(text.trim());
      setStatusMsg('已读取选中文字到可视化编辑区，确认后插入即可', 'ok');
    } catch (e) {
      setStatusMsg(`读取选区失败：${e instanceof Error ? e.message : String(e)}`, 'err');
    }
  }, [officeReady, isPpt, hostLabel, settings, setStatusMsg]);

  return (
    <div className="app">
      <header className="header">
        <div className="brand">
          <img className="logo-img" src="./icons/mythfigai-80.png" alt="MythFigai" />
          <div>
            <div className="title">MythFigai</div>
            <div className="subtitle">
              {isPpt ? '可视化编辑 / 识图 → PPT 原生公式' : '可视化编辑 / 识图 → Word / PPT 原生公式'}
            </div>
          </div>
        </div>
      </header>

      <nav className="tabs">
        {(
          [
            ['latex', '公式编辑'],
            ['image', '图片识别'],
            ['settings', '设置']
          ] as [Tab, string][]
        ).map(([id, label]) => (
          <button
            key={id}
            type="button"
            className={`tab${tab === id ? ' active' : ''}`}
            onClick={() => setTab(id)}
          >
            {label}
          </button>
        ))}
      </nav>

      <main className="content">
        {tab === 'latex' && (
          <div className="panel">
            {editing && (
              <div className="edit-banner">
                <span>
                  ✦ 正在修改文档中已选中的公式{editing.number ? ` ${editing.number}` : ''}
                </span>
                <button
                  type="button"
                  className="link"
                  onClick={() => {
                    setEditing(null);
                    setStatusMsg('已退出原位修改模式，接下来将作为新公式插入', 'info');
                  }}
                >
                  改为新建
                </button>
              </div>
            )}

            <div className="row between">
              <span className="field-label">可视化公式编辑（点击任意位置直接改）</span>
              <button
                type="button"
                className="link"
                onClick={() => void loadSelection()}
                title={`读取 ${hostLabel} 中选中的公式或文字`}
              >
                读取选中公式
              </button>
            </div>

            <VisualEditor
              ref={visualRef}
              value={tex}
              onChange={setTex}
              onSubmit={(m) => void insert(tex, m)}
              placeholder="点击这里直接编辑公式（打 / 自动变分式，^ 上标，_ 下标）"
              minHeight={82}
            />

            <div className="row between muted small">
              <button
                type="button"
                className="link"
                onClick={() => setShowLatexSource((v) => !v)}
              >
                {showLatexSource ? '收起 LaTeX 代码 ▾' : '查看 / 粘贴 LaTeX 代码 ▸'}
              </button>
              {tex && (
                <button
                  type="button"
                  className="link"
                  onClick={() => {
                    setTex('');
                    visualRef.current?.focus();
                  }}
                >
                  清空
                </button>
              )}
            </div>

            {showLatexSource && (
              <textarea
                ref={sourceRef}
                className="editor"
                rows={3}
                spellCheck={false}
                placeholder={'也可直接粘贴 LaTeX，例如：\\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}'}
                value={tex}
                onChange={(e) => setTex(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
                    e.preventDefault();
                    void insert(tex, e.shiftKey ? 'inline' : 'display');
                  }
                }}
              />
            )}

            {isPpt && (
              <div className="row gap wrap ppt-bar">
                <label className="ppt-opt" title="PPT 公式默认字号（pt）">
                  <span>字号</span>
                  <select
                    className="input ppt-select"
                    value={settings.pptFontSize}
                    onChange={(e) => setSettings((s) => ({ ...s, pptFontSize: Number(e.target.value) || 28 }))}
                  >
                    {[18, 20, 24, 28, 32, 36, 44, 54].map((pt) => (
                      <option key={pt} value={pt}>
                        {pt} pt
                      </option>
                    ))}
                  </select>
                </label>
                <label className="ppt-opt" title="PPT 公式默认颜色（浅色/深色背景可快速切换）">
                  <span>颜色</span>
                  <select
                    className="input ppt-select"
                    value={settings.pptColor}
                    onChange={(e) => setSettings((s) => ({ ...s, pptColor: e.target.value }))}
                  >
                    <option value="">跟随主题</option>
                    <option value="000000">黑色</option>
                    <option value="FFFFFF">白色（深色背景）</option>
                    <option value="1D4ED8">蓝色</option>
                    <option value="DC2626">红色</option>
                  </select>
                </label>
              </div>
            )}

            <div className="row gap wrap">
              {editing ? (
                <>
                  <button
                    type="button"
                    className="btn primary"
                    disabled={busy}
                    onClick={() => void insert(tex, editing.mode, false)}
                  >
                    更新此公式
                  </button>
                  <button
                    type="button"
                    className="btn"
                    disabled={busy}
                    onClick={() => void insert(tex, 'display', true)}
                  >
                    另插新公式
                  </button>
                  {isPpt && (
                    <button
                      type="button"
                      className="btn"
                      disabled={busy}
                      onClick={() => void insertImage(tex, false)}
                      title="以透明高清 PNG 原位替换"
                    >
                      更新为图
                    </button>
                  )}
                </>
              ) : (
                <>
                  <button
                    type="button"
                    className="btn primary"
                    disabled={busy}
                    onClick={() => void insert(tex, 'display', true)}
                  >
                    {isPpt ? '插入公式' : '插入独立公式'}
                  </button>
                  <button
                    type="button"
                    className="btn"
                    disabled={busy}
                    onClick={() => void insert(tex, 'inline', true)}
                    title={isPpt ? '光标在文本框内时插入到光标处，否则作为独立公式框插入' : undefined}
                  >
                    插入行内
                  </button>
                  {isPpt && (
                    <button
                      type="button"
                      className="btn"
                      disabled={busy}
                      onClick={() => void insertImage(tex, true)}
                      title="以透明背景高清 PNG 插入（再次点击同样支持回读修改）"
                    >
                      插高清图
                    </button>
                  )}
                  <label className="check compact" title="给独立公式自动加编号">
                    <input
                      type="checkbox"
                      checked={settings.autoNumber}
                      onChange={(e) => setSettings((s) => ({ ...s, autoNumber: e.target.checked }))}
                    />
                    <span>编号</span>
                  </label>
                </>
              )}
            </div>

            <div className="row between muted small">
              <span>
                {editing
                  ? 'Ctrl+Enter 原位更新 · 直接点击上方公式可改内容'
                  : 'Ctrl+Enter 插入独立公式 · Ctrl+Shift+Enter 行内'}
              </span>
            </div>

            <SymbolPalette onInsert={insertSnippet} />

            {history.length > 0 && (
              <section className="card">
                <div className="row between">
                  <h3>最近使用</h3>
                  <button type="button" className="link" onClick={() => setHistory([])}>
                    清除
                  </button>
                </div>
                <ul className="history">
                  {history.slice(0, 8).map((h) => (
                    <li key={h.at}>
                      <button
                        type="button"
                        className="history-item"
                        onClick={() => {
                          setTex(h.tex);
                          visualRef.current?.focus();
                        }}
                        title={h.tex}
                      >
                        {h.tex}
                      </button>
                    </li>
                  ))}
                </ul>
              </section>
            )}
          </div>
        )}

        {tab === 'image' && (
          <ImagePanel
            settings={settings}
            host={host}
            onInsert={(value, mode) => void insert(value, mode, true)}
            onInsertImage={isPpt ? (value) => void insertImage(value, true) : undefined}
            onStatus={setStatusMsg}
          />
        )}

        {tab === 'settings' && (
          <SettingsPanel settings={settings} onChange={setSettings} onStatus={setStatusMsg} />
        )}
      </main>

      <footer className={`status ${status.kind}`}>
        {!officeReady && <span className="dot warn" title="未连接到 Office" />}
        {officeReady && <span className="dot ok" title={`已连接到 ${hostLabel}`} />}
        <span className="status-text">{status.msg}</span>
      </footer>
    </div>
  );
}

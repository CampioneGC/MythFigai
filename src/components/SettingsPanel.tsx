import { useState } from 'react';
import { checkHealth } from '../api';
import type { NumberFormat, OcrEngine, Settings } from '../settings';

interface Props {
  settings: Settings;
  onChange: (s: Settings) => void;
  onStatus: (msg: string, kind?: 'ok' | 'err' | 'info') => void;
}

export default function SettingsPanel({ settings, onChange, onStatus }: Props) {
  const [testing, setTesting] = useState(false);

  const patch = (p: Partial<Settings>) => onChange({ ...settings, ...p });

  const test = async () => {
    setTesting(true);
    try {
      const info = await checkHealth(settings);
      if (info.localReady) {
        onStatus(`服务正常（v${info.version}），本地模型已就绪`, 'ok');
      } else {
        onStatus(`服务在线，但本地模型缺失：${info.localError ?? '请运行 python server/download_models.py'}`, 'err');
      }
    } catch (e) {
      onStatus(`连接失败：${e instanceof Error ? e.message : String(e)}`, 'err');
    } finally {
      setTesting(false);
    }
  };

  return (
    <div className="panel">
      <section className="card">
        <h3>图片识别引擎</h3>
        <div className="radio-list">
          {(
            [
              ['local', '本地离线模型', '免费、不联网，适合印刷体公式'],
              ['openai', '视觉大模型（OpenAI 兼容）', '更准，适合手写与复杂排版，需要 API Key'],
              ['mathpix', 'Mathpix', '公式识别准确率最高，需要账号']
            ] as [OcrEngine, string, string][]
          ).map(([value, title, desc]) => (
            <label className="radio" key={value}>
              <input
                type="radio"
                name="engine"
                checked={settings.engine === value}
                onChange={() => patch({ engine: value })}
              />
              <span>
                <b>{title}</b>
                <small>{desc}</small>
              </span>
            </label>
          ))}
        </div>

        {settings.engine === 'openai' && (
          <div className="form">
            <label className="field-label">接口地址（Base URL）</label>
            <input
              className="input"
              placeholder="https://api.siliconflow.cn/v1"
              value={settings.openai.baseUrl}
              onChange={(e) => patch({ openai: { ...settings.openai, baseUrl: e.target.value } })}
            />
            <label className="field-label">模型名</label>
            <input
              className="input"
              placeholder="Qwen/Qwen2.5-VL-72B-Instruct"
              value={settings.openai.model}
              onChange={(e) => patch({ openai: { ...settings.openai, model: e.target.value } })}
            />
            <label className="field-label">API Key</label>
            <input
              className="input"
              type="password"
              placeholder="sk-..."
              value={settings.openai.apiKey}
              onChange={(e) => patch({ openai: { ...settings.openai, apiKey: e.target.value } })}
            />
            <p className="hint">兼容硅基流动、通义、OpenAI、Ollama 等任何支持图片输入的 /chat/completions 接口。</p>
          </div>
        )}

        {settings.engine === 'mathpix' && (
          <div className="form">
            <label className="field-label">App ID</label>
            <input
              className="input"
              value={settings.mathpix.appId}
              onChange={(e) => patch({ mathpix: { ...settings.mathpix, appId: e.target.value } })}
            />
            <label className="field-label">App Key</label>
            <input
              className="input"
              type="password"
              value={settings.mathpix.appKey}
              onChange={(e) => patch({ mathpix: { ...settings.mathpix, appKey: e.target.value } })}
            />
          </div>
        )}
      </section>

      <section className="card">
        <h3>公式编号</h3>
        <label className="check">
          <input
            type="checkbox"
            checked={settings.autoNumber}
            onChange={(e) => patch({ autoNumber: e.target.checked })}
          />
          <span>插入独立公式时自动编号</span>
        </label>
        <div className="row gap">
          <div className="col grow">
            <label className="field-label">编号样式</label>
            <select
              className="input"
              value={settings.numberFormat}
              onChange={(e) => patch({ numberFormat: e.target.value as NumberFormat })}
            >
              <option value="paren">(1)</option>
              <option value="paren-cn">（1）</option>
              <option value="plain">1</option>
            </select>
          </div>
          <div className="col">
            <label className="field-label">下一个编号</label>
            <input
              className="input narrow"
              type="number"
              min={1}
              value={settings.nextNumber}
              onChange={(e) => patch({ nextNumber: Math.max(1, Number(e.target.value) || 1) })}
            />
          </div>
        </div>
      </section>

      <section className="card">
        <h3>PowerPoint 公式样式</h3>
        <div className="row gap">
          <div className="col">
            <label className="field-label">默认字号（pt）</label>
            <input
              className="input narrow"
              type="number"
              min={8}
              max={120}
              value={settings.pptFontSize}
              onChange={(e) =>
                patch({ pptFontSize: Math.max(8, Math.min(120, Number(e.target.value) || 28)) })
              }
            />
          </div>
          <div className="col grow">
            <label className="field-label">默认颜色</label>
            <select
              className="input"
              value={settings.pptColor}
              onChange={(e) => patch({ pptColor: e.target.value })}
            >
              <option value="">跟随幻灯片主题色</option>
              <option value="000000">黑色 (#000000)</option>
              <option value="FFFFFF">白色 (#FFFFFF，深色背景)</option>
              <option value="1D4ED8">蓝色 (#1D4ED8)</option>
              <option value="DC2626">红色 (#DC2626)</option>
            </select>
          </div>
        </div>
        <p className="hint">PPT 原生公式在插入后也可以直接双击修改内容、字号和颜色。</p>
      </section>

      <section className="card">
        <h3>本地服务</h3>
        <label className="field-label">服务地址（留空则使用当前页面地址）</label>
        <input
          className="input"
          placeholder="https://localhost:8765"
          value={settings.serverUrl}
          onChange={(e) => patch({ serverUrl: e.target.value })}
        />
        <button type="button" className="btn" disabled={testing} onClick={() => void test()}>
          {testing ? '检测中…' : '测试连接'}
        </button>
      </section>
    </div>
  );
}

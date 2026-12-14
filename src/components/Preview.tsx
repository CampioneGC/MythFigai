import katex from 'katex';
import { useMemo } from 'react';

interface Props {
  tex: string;
  display?: boolean;
}

/** KaTeX 预览。预览失败不影响插入（插入走 MathJax，支持的语法更全）。 */
export default function Preview({ tex, display = true }: Props) {
  const { html, error } = useMemo(() => {
    if (!tex.trim()) return { html: '', error: '' };
    try {
      return {
        html: katex.renderToString(tex, {
          displayMode: display,
          throwOnError: true,
          strict: false,
          trust: true
        }),
        error: ''
      };
    } catch (e) {
      return { html: '', error: e instanceof Error ? e.message : String(e) };
    }
  }, [tex, display]);

  if (!tex.trim()) {
    return <div className="preview preview-empty">预览会显示在这里</div>;
  }
  if (error) {
    return <div className="preview preview-error">预览失败：{error}</div>;
  }
  return <div className="preview" dangerouslySetInnerHTML={{ __html: html }} />;
}

/**
 * 把公式插进 Word 文档，并支持点击文档中已有公式自动回读与原位修改替换。
 *
 * 1. 插入时用 Word 不可见内容控件（<w:sdt> + w15:appearance="hidden"）包裹原生 OMML：
 *    - 外观与纯原生公式 100% 一致（无边框、无灰底），仍可在 Word 里直接双击/点击编辑；
 *    - 在 Word 中点击公式任意位置时，通过 parentContentControlOrNullObject 瞬间定位该公式，
 *      调用 getOoxml() → ommlToLatex() 还原为最新结构，并在右侧可视化编辑器中打开；
 *    - 修改完成后点「更新此公式」，直接 cc.insertOoxml(..., replace) 原位替换，不拆段、不重复。
 * 2. 即使点击的是旧版插入或手工在 Word 里创建的未标记原生公式，同样会通过 OMML 反向解析回读。
 */

import { buildMythTag, extractOmmlLatex, parseMythTag } from '../core';

export type InsertMode = 'display' | 'inline';

export interface InsertOutcome {
  warnings: string[];
}

export interface WordSelectedEquation {
  latex: string;
  mode: InsertMode;
  number?: string;
  hasControl: boolean;
  replaceScope: 'control' | 'selection' | 'paragraph';
}

const clean = (s: string | undefined | null) => (s ?? '').replace(/[\r\n]/g, '');

/** 兜底：直接在光标处插入。已知一定成功，代价是可能把段落拆开。 */
async function insertAtCursor(ooxml: string): Promise<void> {
  await Word.run(async (context) => {
    const sel = context.document.getSelection();
    sel.insertOoxml(ooxml, Word.InsertLocation.replace);
    await context.sync();
  });
}

export async function insertEquation(ooxml: string, mode: InsertMode): Promise<InsertOutcome> {
  const warnings: string[] = [];

  try {
    await Word.run(async (context) => {
      const doc = context.document;

      // 有选区时先清空：公式会替换选中的内容（例如选中一段 LaTeX 文本后直接转换）
      let sel = doc.getSelection();
      sel.load('text');
      await context.sync();
      if (sel.text) {
        sel.delete();
        await context.sync();
      }

      sel = doc.getSelection();
      const para = sel.paragraphs.getFirst();
      context.trackedObjects.add(para);
      para.load('text');

      // 光标之后、本段落之内还剩多少文字
      const tailRange = sel.expandTo(para.getRange(Word.RangeLocation.end));
      tailRange.load('text');
      await context.sync();

      const tail = clean(tailRange.text);
      const paraText = clean(para.text);

      try {
        if (mode === 'display') {
          if (!paraText) {
            sel.insertOoxml(ooxml, Word.InsertLocation.replace);
            await context.sync();
            return;
          }

          if (!tail) {
            const fresh = para.insertParagraph('', Word.InsertLocation.after);
            fresh.insertOoxml(ooxml, Word.InsertLocation.replace);
            await context.sync();
            return;
          }

          const next = tailRange.insertParagraph('', Word.InsertLocation.before);
          next.load('text');
          await context.sync();
          if (clean(next.text)) {
            next.getRange(Word.RangeLocation.start).insertOoxml(ooxml, Word.InsertLocation.replace);
          } else {
            next.insertOoxml(ooxml, Word.InsertLocation.replace);
          }
          await context.sync();
          return;
        }

        // ---------- 行内 ----------
        sel.insertOoxml(ooxml, Word.InsertLocation.replace);
        await context.sync();

        if (!tail) return;

        const next = para.getNext();
        next.load(['text', 'isNullObject']);
        await context.sync();
        if (next.isNullObject || clean(next.text) !== tail) {
          warnings.push('未能自动合并段落，行内公式后面的文字可能被换到了下一行，请手动调整。');
          return;
        }
        para
          .getRange(Word.RangeLocation.end)
          .expandTo(next.getRange(Word.RangeLocation.start))
          .delete();
        await context.sync();
      } finally {
        context.trackedObjects.remove(para);
      }
    });
  } catch (err) {
    try {
      await insertAtCursor(ooxml);
      warnings.push(
        `自动排版未成功（${err instanceof Error ? err.message : String(err)}），已改为在光标处直接插入，请检查段落是否被拆开。`
      );
    } catch (err2) {
      throw new Error(
        `Word 拒绝了插入：${err2 instanceof Error ? err2.message : String(err2)}`
      );
    }
  }

  return { warnings };
}

/** 检测 Word 当前光标/选区是否位于某个公式上，若是则解析并返回 LaTeX 及元数据。 */
export async function readSelectedWordEquation(): Promise<WordSelectedEquation | null> {
  try {
    return await Word.run(async (context) => {
      const sel = context.document.getSelection();

      // 1. 优先命中包裹公式的隐藏内容控件（支持在公式任意位置单击即回读）
      const parentCc = sel.parentContentControlOrNullObject;
      parentCc.load(['isNullObject', 'tag']);
      const childCcs = sel.contentControls;
      childCcs.load('items/tag');
      await context.sync();

      let targetCc: Word.ContentControl | null = null;
      if (!parentCc.isNullObject && parseMythTag(parentCc.tag)) {
        targetCc = parentCc;
      } else if (childCcs.items.length === 1 && parseMythTag(childCcs.items[0].tag)) {
        targetCc = childCcs.items[0];
      }

      if (targetCc) {
        const meta = parseMythTag(targetCc.tag)!;
        const ccOoxml = targetCc.getOoxml();
        await context.sync();
        const extracted = extractOmmlLatex(ccOoxml.value);
        if (extracted) {
          return {
            latex: extracted.latex,
            mode: meta.mode,
            number: meta.number,
            hasControl: true,
            replaceScope: 'control' as const
          };
        }
      }

      // 2. 兼容未标记的普通原生 Word 公式（旧版插件插入或手工 Alt+= 编写的公式）
      const selOoxml = sel.getOoxml();
      const para = sel.paragraphs.getFirst();
      const paraOoxml = para.getOoxml();
      await context.sync();

      const fromSel = extractOmmlLatex(selOoxml.value);
      if (fromSel) {
        return {
          latex: fromSel.latex,
          mode: fromSel.isDisplay ? 'display' : 'inline',
          hasControl: false,
          replaceScope: 'selection' as const
        };
      }

      const fromPara = extractOmmlLatex(paraOoxml.value);
      if (fromPara && fromPara.isDisplay) {
        return {
          latex: fromPara.latex,
          mode: 'display',
          hasControl: false,
          replaceScope: 'paragraph' as const
        };
      }

      return null;
    });
  } catch {
    return null;
  }
}

/** 原位更新 Word 中当前选中的公式（优先替换隐藏内容控件内部，避免嵌套或拆段）。 */
export async function updateSelectedWordEquation(
  ooxmlUnwrapped: string,
  ooxmlWrapped: string,
  mode: InsertMode,
  number?: string
): Promise<InsertOutcome> {
  const warnings: string[] = [];

  const updated = await Word.run(async (context) => {
    const sel = context.document.getSelection();
    const parentCc = sel.parentContentControlOrNullObject;
    parentCc.load(['isNullObject', 'tag']);
    const childCcs = sel.contentControls;
    childCcs.load('items/tag');
    await context.sync();

    let targetCc: Word.ContentControl | null = null;
    if (!parentCc.isNullObject && parseMythTag(parentCc.tag)) {
      targetCc = parentCc;
    } else if (childCcs.items.length === 1 && parseMythTag(childCcs.items[0].tag)) {
      targetCc = childCcs.items[0];
    }

    if (targetCc) {
      const nextTag = buildMythTag(mode, mode === 'display' ? number : undefined);
      try {
        targetCc.tag = nextTag;
        targetCc.clear();
        targetCc.insertOoxml(ooxmlUnwrapped, Word.InsertLocation.replace);
        await context.sync();
        return true;
      } catch {
        // 跨类型切换（例如行内控件改带编号表格公式）时，直接整块替换为新控件
        const whole = targetCc.getRange(Word.RangeLocation.whole);
        whole.insertOoxml(ooxmlWrapped, Word.InsertLocation.replace);
        await context.sync();
        return true;
      }
    }

    // 未标记公式：尝试直接替换选区或整段独立公式（顺便升级为隐藏内容控件）
    const selOoxml = sel.getOoxml();
    const para = sel.paragraphs.getFirst();
    const paraOoxml = para.getOoxml();
    await context.sync();

    if (extractOmmlLatex(selOoxml.value)) {
      sel.insertOoxml(ooxmlWrapped, Word.InsertLocation.replace);
      await context.sync();
      return true;
    }

    const fromPara = extractOmmlLatex(paraOoxml.value);
    if (fromPara && fromPara.isDisplay) {
      para.insertOoxml(ooxmlWrapped, Word.InsertLocation.replace);
      await context.sync();
      return true;
    }

    return false;
  });

  if (!updated) {
    const res = await insertEquation(ooxmlWrapped, mode);
    warnings.push('原公式选区已变化，已改为在当前光标处重新插入。', ...res.warnings);
  }

  return { warnings };
}

/** 读取 Word 中当前选中的文字（若选中了公式则优先返回公式 LaTeX） */
export async function getSelectionText(): Promise<string> {
  const eq = await readSelectedWordEquation();
  if (eq?.latex) return eq.latex;
  return Word.run(async (context) => {
    const sel = context.document.getSelection();
    sel.load('text');
    await context.sync();
    return sel.text ?? '';
  });
}

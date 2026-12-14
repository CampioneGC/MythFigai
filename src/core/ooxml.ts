/**
 * 把 OMML 片段包装成 Office.js `Range.insertOoxml()` 所需的 flat OPC 包。
 *
 * Office.js 的 insertOoxml 不接受裸 OOXML，必须是带 pkg:package 的"扁平包"，
 * 里面至少要有 /_rels/.rels 和 /word/document.xml 两个 part。
 */

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" ' +
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const RELS_CT = 'application/vnd.openxmlformats-package.relationships+xml';
const DOC_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';

export const MYTH_TAG_PREFIX = 'mythfigai|';

export interface MythTagMeta {
  mode: 'display' | 'inline';
  number?: string;
}

export function buildMythTag(mode: 'display' | 'inline', number?: string): string {
  const raw = number ? `${MYTH_TAG_PREFIX}${mode}|${number}` : `${MYTH_TAG_PREFIX}${mode}`;
  // Word ContentControl.Tag 上限 64 字符
  return raw.slice(0, 64);
}

export function parseMythTag(tag: string | undefined | null): MythTagMeta | null {
  if (!tag || !tag.startsWith(MYTH_TAG_PREFIX)) return null;
  const parts = tag.slice(MYTH_TAG_PREFIX.length).split('|');
  const mode = parts[0] === 'inline' ? 'inline' : 'display';
  const number = parts[1] || undefined;
  return { mode, number };
}

export interface OoxmlOptions {
  /** true = 独立成行的显示公式；false = 行内公式 */
  display: boolean;
  /** 公式编号文本，例如 "(1)"；仅对显示公式有意义 */
  number?: string;
  /** 是否包裹不可见内容控件以便点击公式自动回读与原位更新（默认 true；更新已有控件内部时传 false） */
  wrapControl?: boolean;
}

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function wrapPackage(bodyContent: string): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
    `<pkg:part pkg:name="/_rels/.rels" pkg:contentType="${RELS_CT}" pkg:padding="512"><pkg:xmlData>` +
    `<Relationships xmlns="${RELS_NS}"><Relationship Id="rId1" Type="${DOC_REL}" Target="word/document.xml"/></Relationships>` +
    '</pkg:xmlData></pkg:part>' +
    `<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="${RELS_CT}" pkg:padding="512"><pkg:xmlData>` +
    `<Relationships xmlns="${RELS_NS}"/>` +
    '</pkg:xmlData></pkg:part>' +
    `<pkg:part pkg:name="/word/document.xml" pkg:contentType="${DOC_CT}"><pkg:xmlData>` +
    `<w:document ${NS}><w:body>${bodyContent}</w:body></w:document>` +
    '</pkg:xmlData></pkg:part></pkg:package>'
  );
}

/**
 * 带编号的公式：用一个三列无边框表格实现"公式居中 + 编号右对齐"。
 * 表格宽度按百分比设置，因此不依赖页面宽度，任何版式都能对齐。
 */
function numberedTable(mathPara: string, number: string): string {
  const edges = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
  const borders =
    '<w:tblBorders>' +
    edges.map((e) => `<w:${e} w:val="none" w:sz="0" w:space="0" w:color="auto"/>`).join('') +
    '</w:tblBorders>';
  const cell = (w: number, inner: string, vAlign = false) =>
    `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="pct"/>` +
    (vAlign ? '<w:vAlign w:val="center"/>' : '') +
    `</w:tcPr>${inner}</w:tc>`;

  return (
    '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/>' +
    borders +
    '<w:tblLayout w:type="fixed"/>' +
    '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>' +
    '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>' +
    '</w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="3000"/><w:gridCol w:w="1000"/></w:tblGrid>' +
    '<w:tr>' +
    cell(1000, '<w:p/>') +
    cell(3000, `<w:p>${mathPara}</w:p>`, true) +
    cell(
      1000,
      `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>${esc(number)}</w:t></w:r></w:p>`,
      true
    ) +
    '</w:tr></w:tbl>'
  );
}

function wrapHiddenSdt(inner: string, tag: string): string {
  return (
    `<w:sdt>` +
    `<w:sdtPr><w:tag w:val="${esc(tag)}"/><w15:appearance w15:val="hidden"/></w:sdtPr>` +
    `<w:sdtContent>${inner}</w:sdtContent>` +
    `</w:sdt>`
  );
}

/** 生成可直接交给 insertOoxml 的 XML 字符串 */
export function buildOoxml(ommlInner: string, opts: OoxmlOptions): string {
  const math = opts.display
    ? `<m:oMathPara><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr><m:oMath>${ommlInner}</m:oMath></m:oMathPara>`
    : `<m:oMath>${ommlInner}</m:oMath>`;

  const wrap = opts.wrapControl !== false;
  const tag = buildMythTag(opts.display ? 'display' : 'inline', opts.display ? opts.number : undefined);

  let body: string;
  if (opts.display && opts.number) {
    const tbl = numberedTable(math, opts.number);
    body = wrap ? wrapHiddenSdt(tbl, tag) : tbl;
  } else if (opts.display) {
    const p = `<w:p>${math}</w:p>`;
    body = wrap ? wrapHiddenSdt(p, tag) : p;
  } else {
    body = `<w:p>${wrap ? wrapHiddenSdt(math, tag) : math}</w:p>`;
  }

  return wrapPackage(body);
}

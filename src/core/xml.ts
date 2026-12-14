/**
 * 极简 XML 解析器。
 * 只为解析 MathJax 输出的 MathML 而生，不依赖 DOM，
 * 因此同一份代码可以在浏览器、Node、Worker 里运行。
 */

export interface XNode {
  /** 标签名（去掉命名空间前缀） */
  name: string;
  attrs: Record<string, string>;
  children: XNode[];
  /** 直接文本内容（已解码实体，不含子节点文本） */
  text: string;
}

const NAMED_ENTITIES: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: '\u00a0'
};

export function decodeEntities(s: string): string {
  if (s.indexOf('&') === -1) return s;
  return s.replace(/&(#x?[0-9a-fA-F]+|[a-zA-Z]+);/g, (m, body: string) => {
    if (body[0] === '#') {
      const hex = body[1] === 'x' || body[1] === 'X';
      const code = parseInt(hex ? body.slice(2) : body.slice(1), hex ? 16 : 10);
      return Number.isFinite(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : m;
    }
    return NAMED_ENTITIES[body] ?? m;
  });
}

function findTagEnd(src: string, from: number): number {
  let quote = '';
  for (let i = from; i < src.length; i++) {
    const ch = src[i];
    if (quote) {
      if (ch === quote) quote = '';
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === '>') {
      return i;
    }
  }
  return -1;
}

function localName(name: string): string {
  const i = name.indexOf(':');
  return i === -1 ? name : name.slice(i + 1);
}

/** 解析 XML 字符串，返回根节点（若有多余内容则忽略）。 */
export function parseXml(src: string): XNode {
  const root: XNode = { name: '#root', attrs: {}, children: [], text: '' };
  const stack: XNode[] = [root];
  let pos = 0;

  const pushText = (raw: string) => {
    if (!raw) return;
    stack[stack.length - 1].text += decodeEntities(raw);
  };

  while (pos < src.length) {
    const lt = src.indexOf('<', pos);
    if (lt === -1) {
      pushText(src.slice(pos));
      break;
    }
    if (lt > pos) pushText(src.slice(pos, lt));

    if (src.startsWith('<!--', lt)) {
      const end = src.indexOf('-->', lt + 4);
      pos = end === -1 ? src.length : end + 3;
      continue;
    }
    if (src.startsWith('<![CDATA[', lt)) {
      const end = src.indexOf(']]>', lt + 9);
      const stop = end === -1 ? src.length : end;
      stack[stack.length - 1].text += src.slice(lt + 9, stop);
      pos = end === -1 ? src.length : end + 3;
      continue;
    }
    if (src.startsWith('<?', lt) || src.startsWith('<!', lt)) {
      const end = src.indexOf('>', lt);
      pos = end === -1 ? src.length : end + 1;
      continue;
    }

    const gt = findTagEnd(src, lt + 1);
    if (gt === -1) break;
    const raw = src.slice(lt + 1, gt);
    pos = gt + 1;

    if (raw[0] === '/') {
      if (stack.length > 1) stack.pop();
      continue;
    }

    const selfClosing = raw.endsWith('/');
    const body = selfClosing ? raw.slice(0, -1) : raw;
    const nameMatch = /^([^\s/>]+)/.exec(body);
    if (!nameMatch) continue;
    const name = localName(nameMatch[1]);

    const attrs: Record<string, string> = {};
    const attrRe = /([^\s=/>]+)\s*=\s*("([^"]*)"|'([^']*)')/g;
    attrRe.lastIndex = nameMatch[1].length;
    let am: RegExpExecArray | null;
    while ((am = attrRe.exec(body))) {
      attrs[localName(am[1])] = decodeEntities(am[3] ?? am[4] ?? '');
    }

    const node: XNode = { name, attrs, children: [], text: '' };
    stack[stack.length - 1].children.push(node);
    if (!selfClosing) stack.push(node);
  }

  return root;
}

/** 节点及其所有后代的文本拼接。 */
export function textContent(node: XNode): string {
  if (!node.children.length) return node.text;
  let out = node.text;
  for (const c of node.children) out += textContent(c);
  return out;
}

/** 在树中查找第一个满足条件的节点（深度优先）。 */
export function findNode(node: XNode, pred: (n: XNode) => boolean): XNode | null {
  if (pred(node)) return node;
  for (const c of node.children) {
    const r = findNode(c, pred);
    if (r) return r;
  }
  return null;
}

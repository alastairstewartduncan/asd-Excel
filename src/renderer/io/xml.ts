// A small XML reader for the parts of Excel files that ExcelJS doesn't cover. Namespace prefixes are
// dropped, because Excel files use fixed ones ("c:chart" and "x14:sparkline" become "chart" and "sparkline").

export interface XNode {
  name: string;
  attrs: Record<string, string>;
  kids: XNode[];
  text: string;
}

const ENTITIES: Record<string, string> = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };

export function unescapeXml(s: string): string {
  if (!s.includes("&")) return s;
  return s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (all, e: string) => {
    if (e[0] === "#") {
      const n = /^#x/i.test(e) ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return n > 0 && n <= 0x10ffff ? String.fromCodePoint(n) : "";
    }
    return ENTITIES[e] ?? all;
  });
}

export const escapeXml = (s: string) =>
  // eslint-disable-next-line no-control-regex
  s.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

const local = (name: string) => name.slice(name.indexOf(":") + 1);

export function parseAttrs(text: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const m of text.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) out[local(m[1])] = unescapeXml(m[2] ?? m[3]);
  return out;
}

/** Reads a document or a fragment. The result is a root whose children are the top elements. */
export function parseXml(src: string): XNode {
  const root: XNode = { name: "", attrs: {}, kids: [], text: "" };
  const stack = [root];
  const re = /<!--[\s\S]*?-->|<!\[CDATA\[([\s\S]*?)\]\]>|<\?[\s\S]*?\?>|<!(?:[^>])*>|<\/[^>]+>|<([^\s/>]+)((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>|[^<]+/g;
  for (const m of src.matchAll(re)) {
    const top = stack[stack.length - 1];
    if (m[2] !== undefined) {
      const node: XNode = { name: local(m[2]), attrs: parseAttrs(m[3]), kids: [], text: "" };
      top.kids.push(node);
      if (!m[4]) stack.push(node);
    } else if (m[1] !== undefined) top.text += m[1];
    else if (m[0].startsWith("</")) {
      if (stack.length > 1) stack.pop();
    } else if (m[0][0] !== "<") top.text += unescapeXml(m[0]);
  }
  return root;
}

/** The first child with a name, following a path such as "chart/plotArea". */
export function child(n: XNode | undefined, path: string): XNode | undefined {
  let cur = n;
  for (const p of path.split("/")) cur = cur?.kids.find((k) => k.name === p);
  return cur;
}

export const children = (n: XNode | undefined, name: string) => n?.kids.filter((k) => k.name === name) ?? [];

/** Every element with a name, at any depth. */
export function findAll(n: XNode | undefined, name: string, out: XNode[] = []): XNode[] {
  for (const k of n?.kids ?? []) {
    if (k.name === name) out.push(k);
    findAll(k, name, out);
  }
  return out;
}

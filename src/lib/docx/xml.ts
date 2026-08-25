/**
 * A deliberately small, read-only XML parser.
 *
 * WordprocessingML is well-formed and we only ever read it, so this avoids both
 * a dependency and the browser/Node split of `DOMParser` (which does not exist
 * in the test environment). Writing is done by generating strings, not by
 * mutating a tree, so no serializer is needed here.
 */

export type XmlElement = {
  name: string;
  attrs: Record<string, string>;
  children: XmlNode[];
};

export type XmlNode = XmlElement | { text: string };

export function isElement(node: XmlNode): node is XmlElement {
  return (node as XmlElement).name !== undefined;
}

const ENTITIES: Record<string, string> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
};

export function decodeEntities(value: string): string {
  return value.replace(/&(#x?[0-9a-fA-F]+|[a-zA-Z]+);/g, (match, body: string) => {
    if (body.startsWith("#x") || body.startsWith("#X")) {
      const code = Number.parseInt(body.slice(2), 16);
      return Number.isNaN(code) ? match : String.fromCodePoint(code);
    }
    if (body.startsWith("#")) {
      const code = Number.parseInt(body.slice(1), 10);
      return Number.isNaN(code) ? match : String.fromCodePoint(code);
    }
    const named = ENTITIES[body];
    return named ?? match;
  });
}

/** Escape a string for use as XML text or an attribute value. */
export function escapeXml(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

const ATTR_RE = /([\w:.-]+)\s*=\s*("([^"]*)"|'([^']*)')/g;

function parseAttrs(source: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  ATTR_RE.lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = ATTR_RE.exec(source))) {
    const name = match[1];
    if (!name) continue;
    attrs[name] = decodeEntities(match[3] ?? match[4] ?? "");
  }
  return attrs;
}

export function parseXml(source: string): XmlElement {
  const root: XmlElement = { name: "#root", attrs: {}, children: [] };
  const stack: XmlElement[] = [root];
  let i = 0;

  const top = (): XmlElement => stack[stack.length - 1] ?? root;

  while (i < source.length) {
    const lt = source.indexOf("<", i);
    if (lt === -1) {
      const tail = source.slice(i);
      if (tail) top().children.push({ text: decodeEntities(tail) });
      break;
    }
    if (lt > i) {
      top().children.push({ text: decodeEntities(source.slice(i, lt)) });
    }

    // Skip declarations, comments, doctypes and processing instructions.
    if (source.startsWith("<!--", lt)) {
      const end = source.indexOf("-->", lt);
      i = end === -1 ? source.length : end + 3;
      continue;
    }
    if (source.startsWith("<![CDATA[", lt)) {
      const end = source.indexOf("]]>", lt);
      const stop = end === -1 ? source.length : end;
      top().children.push({ text: source.slice(lt + 9, stop) });
      i = end === -1 ? source.length : end + 3;
      continue;
    }
    if (source.startsWith("<?", lt) || source.startsWith("<!", lt)) {
      const end = source.indexOf(">", lt);
      i = end === -1 ? source.length : end + 1;
      continue;
    }

    const gt = source.indexOf(">", lt);
    if (gt === -1) break;
    const raw = source.slice(lt + 1, gt);

    if (raw.startsWith("/")) {
      const name = raw.slice(1).trim();
      // Pop to the matching element; tolerate (but do not require) imbalance.
      for (let s = stack.length - 1; s > 0; s -= 1) {
        if (stack[s]?.name === name) {
          stack.length = s;
          break;
        }
      }
      i = gt + 1;
      continue;
    }

    const selfClosing = raw.endsWith("/");
    const body = selfClosing ? raw.slice(0, -1) : raw;
    const nameMatch = /^([\w:.-]+)/.exec(body);
    const name = nameMatch?.[1] ?? "";
    const element: XmlElement = {
      name,
      attrs: parseAttrs(body.slice(name.length)),
      children: [],
    };
    top().children.push(element);
    if (!selfClosing) stack.push(element);
    i = gt + 1;
  }

  return root;
}

export function childElements(element: XmlElement, name?: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const child of element.children) {
    if (!isElement(child)) continue;
    if (name === undefined || child.name === name) out.push(child);
  }
  return out;
}

export function firstChild(element: XmlElement, name: string): XmlElement | null {
  for (const child of element.children) {
    if (isElement(child) && child.name === name) return child;
  }
  return null;
}

/** Find the first descendant with the given tag name, depth-first. */
export function findDescendant(element: XmlElement, name: string): XmlElement | null {
  for (const child of element.children) {
    if (!isElement(child)) continue;
    if (child.name === name) return child;
    const nested = findDescendant(child, name);
    if (nested) return nested;
  }
  return null;
}

export function descendants(element: XmlElement, name: string): XmlElement[] {
  const out: XmlElement[] = [];
  const walk = (node: XmlElement) => {
    for (const child of node.children) {
      if (!isElement(child)) continue;
      if (child.name === name) out.push(child);
      walk(child);
    }
  };
  walk(element);
  return out;
}

/** Concatenated text of every descendant text node. */
export function textOf(element: XmlElement): string {
  let out = "";
  const walk = (node: XmlElement) => {
    for (const child of node.children) {
      if (isElement(child)) walk(child);
      else out += child.text;
    }
  };
  walk(element);
  return out;
}

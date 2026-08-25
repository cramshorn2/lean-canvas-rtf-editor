import type { ListKind } from "../rtf/canvas";
import { type DocxPackage, readPart } from "./package";
import { childElements, firstChild, parseXml } from "./xml";

/**
 * Word holds list formatting in `numbering.xml`: a paragraph points at a
 * `numId`, which points at an `abstractNumId`, which defines the format per
 * level ("bullet", "decimal", ...). Resolving this is what lets us tell a real
 * bulleted item apart from a real numbered item when no marker characters exist
 * anywhere in the document text.
 */
export type NumberingTable = {
  /** numId -> level -> resolved kind */
  kindByNumId: Map<string, Map<number, ListKind>>;
  /** numId -> level -> literal bullet glyph, when the format is a bullet */
  glyphByNumId: Map<string, Map<number, string>>;
  /** A numId defining a plain bullet list, reused for newly added items. */
  defaultBulletNumId: string | null;
  /** A numId defining a decimal list, reused for newly added items. */
  defaultNumberNumId: string | null;
};

function kindFromFormat(format: string): ListKind {
  if (format === "bullet") return "bullet";
  if (format === "none") return "none";
  // decimal, lowerLetter, upperRoman, ordinal, ... all render as an ordered list.
  return "number";
}

export function emptyNumbering(): NumberingTable {
  return {
    kindByNumId: new Map(),
    glyphByNumId: new Map(),
    defaultBulletNumId: null,
    defaultNumberNumId: null,
  };
}

export function readNumbering(pkg: DocxPackage): NumberingTable {
  const table = emptyNumbering();
  const xml = readPart(pkg, "word/numbering.xml");
  if (!xml) return table;

  const root = parseXml(xml);
  const numbering = firstChild(root, "w:numbering");
  if (!numbering) return table;

  // abstractNumId -> level -> { kind, glyph }
  const abstract = new Map<string, Map<number, { kind: ListKind; glyph: string }>>();
  for (const node of childElements(numbering, "w:abstractNum")) {
    const id = node.attrs["w:abstractNumId"];
    if (id === undefined) continue;
    const levels = new Map<number, { kind: ListKind; glyph: string }>();
    for (const lvl of childElements(node, "w:lvl")) {
      const level = Number.parseInt(lvl.attrs["w:ilvl"] ?? "0", 10);
      const format = firstChild(lvl, "w:numFmt")?.attrs["w:val"] ?? "bullet";
      const text = firstChild(lvl, "w:lvlText")?.attrs["w:val"] ?? "";
      levels.set(Number.isNaN(level) ? 0 : level, {
        kind: kindFromFormat(format),
        glyph: text,
      });
    }
    abstract.set(id, levels);
  }

  for (const node of childElements(numbering, "w:num")) {
    const numId = node.attrs["w:numId"];
    const abstractId = firstChild(node, "w:abstractNumId")?.attrs["w:val"];
    if (numId === undefined || abstractId === undefined) continue;
    const levels = abstract.get(abstractId);
    if (!levels) continue;

    const kinds = new Map<number, ListKind>();
    const glyphs = new Map<number, string>();
    for (const [level, info] of levels) {
      kinds.set(level, info.kind);
      if (info.kind === "bullet" && info.glyph) glyphs.set(level, info.glyph);
    }
    table.kindByNumId.set(numId, kinds);
    table.glyphByNumId.set(numId, glyphs);

    const topLevel = kinds.get(0);
    if (topLevel === "bullet" && !table.defaultBulletNumId) table.defaultBulletNumId = numId;
    if (topLevel === "number" && !table.defaultNumberNumId) table.defaultNumberNumId = numId;
  }

  return table;
}

export function resolveListKind(
  table: NumberingTable,
  numId: string | null,
  level: number,
): ListKind {
  if (numId === null) return "none";
  const kinds = table.kindByNumId.get(numId);
  if (!kinds) return "bullet";
  return kinds.get(level) ?? kinds.get(0) ?? "bullet";
}

export function resolveGlyph(
  table: NumberingTable,
  numId: string | null,
  level: number,
): string | undefined {
  if (numId === null) return undefined;
  const glyphs = table.glyphByNumId.get(numId);
  return glyphs?.get(level) ?? glyphs?.get(0);
}

/** The numId to use when writing a line of the given kind back out. */
export function numIdForKind(table: NumberingTable, kind: ListKind): string | null {
  if (kind === "bullet") return table.defaultBulletNumId;
  if (kind === "number") return table.defaultNumberNumId;
  return null;
}

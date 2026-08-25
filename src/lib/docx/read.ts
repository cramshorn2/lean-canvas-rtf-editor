import {
  BLOCK_IDS,
  type BlockId,
  type CanvasSection,
  type LeanCanvas,
  type Line,
  emptyCanvas,
  looksLikeBlockHeading,
  matchBlockHeading,
  matchSubHeading,
} from "../rtf/canvas";
import type { ImportReport } from "../rtf/parse";
import {
  type NumberingTable,
  readNumbering,
  resolveGlyph,
  resolveListKind,
} from "./numbering";
import { type DocxPackage, looksLikeDocx, readPackage, readPart } from "./package";
import {
  type XmlElement,
  childElements,
  descendants,
  firstChild,
  isElement,
  parseXml,
  textOf,
} from "./xml";

/** One paragraph of the source document, flattened to what the canvas needs. */
export type DocxParagraph = {
  text: string;
  /** True when every non-empty run in the paragraph is bold (a heading). */
  isHeading: boolean;
  /** Number of leading characters that were bold (a bold lead-in). */
  boldLead: number;
  list: Line["list"];
  glyph: string | undefined;
};

export type DocxImport = {
  canvas: LeanCanvas;
  report: ImportReport;
  /** The untouched source package, kept so export can rewrite it in place. */
  pkg: DocxPackage;
  numbering: NumberingTable;
  /** Revisions already present in the uploaded file. */
  existingRevisions: { author: string; kind: "insert" | "delete"; text: string }[];
  /** Comments already present in the uploaded file. */
  comments: { id: string; author: string; text: string }[];
};

function runIsBold(run: XmlElement): boolean {
  const props = firstChild(run, "w:rPr");
  if (!props) return false;
  const bold = firstChild(props, "w:b");
  if (!bold) return false;
  const value = bold.attrs["w:val"];
  return value === undefined || value === "1" || value === "true";
}

function runText(run: XmlElement): string {
  let out = "";
  for (const child of run.children) {
    if (!isElement(child)) continue;
    if (child.name === "w:t" || child.name === "w:delText") out += textOf(child);
    else if (child.name === "w:tab") out += "\t";
    else if (child.name === "w:br") out += "\n";
  }
  return out;
}

/**
 * Flatten a `w:p`. Runs inside `w:del` are skipped: a deletion that is already
 * tracked in the source is not part of the current text of the document.
 */
function readParagraph(paragraph: XmlElement, numbering: NumberingTable): DocxParagraph {
  let text = "";
  let boldLead = 0;
  let sawPlain = false;
  let sawBold = false;

  const walk = (node: XmlElement, insideDelete: boolean) => {
    for (const child of node.children) {
      if (!isElement(child)) continue;
      if (child.name === "w:del") {
        walk(child, true);
        continue;
      }
      if (child.name === "w:r") {
        if (insideDelete) continue;
        const value = runText(child);
        if (!value) continue;
        const bold = runIsBold(child);
        if (bold) {
          sawBold = true;
          // Only a bold run at the very start counts as a lead-in.
          if (!sawPlain) boldLead = text.length + value.length;
        } else if (value.trim()) {
          sawPlain = true;
        }
        text += value;
        continue;
      }
      // w:ins, w:hyperlink, w:smartTag and friends wrap runs.
      walk(child, insideDelete);
    }
  };
  walk(paragraph, false);

  const props = firstChild(paragraph, "w:pPr");
  const numPr = props ? firstChild(props, "w:numPr") : null;
  const numId = numPr ? (firstChild(numPr, "w:numId")?.attrs["w:val"] ?? null) : null;
  const levelRaw = numPr ? (firstChild(numPr, "w:ilvl")?.attrs["w:val"] ?? "0") : "0";
  const level = Number.parseInt(levelRaw, 10);
  const list = resolveListKind(numbering, numId, Number.isNaN(level) ? 0 : level);

  return {
    text: text.replace(/\s+$/, ""),
    isHeading: sawBold && !sawPlain && text.trim().length > 0,
    boldLead: sawPlain ? boldLead : 0,
    list,
    glyph: list === "bullet" ? resolveGlyph(numbering, numId, level || 0) : undefined,
  };
}

function toLine(paragraph: DocxParagraph, src: number): Line {
  return {
    text: paragraph.text,
    list: paragraph.list,
    glyph: paragraph.glyph,
    boldLead: paragraph.boldLead || undefined,
    src,
  };
}

/** Read every paragraph of the body in document order, table cells included. */
export function readBodyParagraphs(
  pkg: DocxPackage,
  numbering: NumberingTable,
): DocxParagraph[] {
  const xml = readPart(pkg, "word/document.xml");
  if (!xml) return [];
  const body = firstChild(parseXml(xml), "w:document");
  const root = body ? firstChild(body, "w:body") : null;
  if (!root) return [];
  return descendants(root, "w:p").map((p) => readParagraph(p, numbering));
}

function readComments(pkg: DocxPackage): DocxImport["comments"] {
  const xml = readPart(pkg, "word/comments.xml");
  if (!xml) return [];
  const root = firstChild(parseXml(xml), "w:comments");
  if (!root) return [];
  return childElements(root, "w:comment").map((comment) => ({
    id: comment.attrs["w:id"] ?? "",
    author: comment.attrs["w:author"] ?? "Unknown",
    text: textOf(comment).trim(),
  }));
}

function readExistingRevisions(pkg: DocxPackage): DocxImport["existingRevisions"] {
  const xml = readPart(pkg, "word/document.xml");
  if (!xml) return [];
  const root = parseXml(xml);
  const out: DocxImport["existingRevisions"] = [];
  for (const [tag, kind] of [
    ["w:ins", "insert"],
    ["w:del", "delete"],
  ] as const) {
    for (const node of descendants(root, tag)) {
      const text = textOf(node).trim();
      if (!text) continue;
      out.push({ author: node.attrs["w:author"] ?? "Unknown", kind, text });
    }
  }
  return out;
}

/**
 * Map a Word document onto the canvas using the same rules as the RTF importer:
 * bold paragraphs are headings that select a destination, everything else is
 * content for the destination that is currently open. Nothing is reworded and
 * nothing is dropped — unmatched headings open a trailing section instead.
 */
export function parseDocx(data: Uint8Array): DocxImport {
  const pkg = readPackage(data);
  if (!looksLikeDocx(pkg)) {
    throw new Error("That file is not a Word (.docx) document.");
  }
  const numbering = readNumbering(pkg);
  const paragraphs = readBodyParagraphs(pkg, numbering);

  const canvas = emptyCanvas();
  const mappedHeadings: ImportReport["mappedHeadings"] = [];
  const warnings: string[] = [];
  const metaSeen: string[] = [];

  type Target =
    | { kind: "block"; block: BlockId; sub: boolean }
    | { kind: "section"; section: CanvasSection };
  type Phase = "meta" | "blocks" | "sections";
  // Held in one mutable record so the helper below can update both fields
  // without the loop's narrowing going stale.
  const st: { phase: Phase; target: Target | null } = { phase: "meta", target: null };
  let titleTaken = false;

  /**
   * Open a trailing section. `enterSections` is false for stray text found
   * above the canvas table: that text is kept verbatim in its own section, but
   * the importer must stay in the meta phase so the block headings that follow
   * are still recognised.
   */
  const openSection = (heading: string, enterSections = true, src?: number): CanvasSection => {
    const section: CanvasSection = { heading, headingSrc: src, lines: [] };
    canvas.sections.push(section);
    if (enterSections) st.phase = "sections";
    st.target = { kind: "section", section };
    return section;
  };

  for (const [index, paragraph] of paragraphs.entries()) {
    const text = paragraph.text.trim();
    if (!text) continue;

    if (paragraph.isHeading) {
      const blockId = matchBlockHeading(text);
      if (blockId && st.phase !== "sections") {
        st.phase = "blocks";
        canvas.blocks[blockId].heading = paragraph.text;
        canvas.blocks[blockId].headingSrc = index;
        st.target = { kind: "block", block: blockId, sub: false };
        mappedHeadings.push({ heading: paragraph.text, destination: blockId });
        continue;
      }
      const subId = st.phase === "blocks" ? matchSubHeading(text) : null;
      if (subId) {
        canvas.blocks[subId].subHeading = paragraph.text;
        canvas.blocks[subId].subHeadingSrc = index;
        canvas.blocks[subId].sub = canvas.blocks[subId].sub ?? [];
        st.target = { kind: "block", block: subId, sub: true };
        mappedHeadings.push({ heading: paragraph.text, destination: `${subId} sub` });
        continue;
      }
      if (st.phase === "meta" && !titleTaken) {
        canvas.meta.title = paragraph.text;
        canvas.meta.titleSrc = index;
        titleTaken = true;
        continue;
      }
      if (looksLikeBlockHeading(text) && st.phase !== "sections") {
        warnings.push(`Heading was not mapped to a Lean Canvas block: ${text}`);
      }
      openSection(paragraph.text, true, index);
      continue;
    }

    if (st.phase === "meta") {
      const applied = applyDocxMeta(canvas, text);
      if (applied.length) {
        metaSeen.push(...applied);
        continue;
      }
      if (!canvas.meta.subtitle && !st.target) {
        canvas.meta.subtitle = paragraph.text;
        canvas.meta.subtitleSrc = index;
        continue;
      }
    }

    const line = toLine(paragraph, index);
    const current: Target | null = st.target;
    if (!current) {
      openSection("", st.phase !== "meta").lines.push(line);
      continue;
    }
    if (current.kind === "section") {
      current.section.lines.push(line);
      continue;
    }
    const block = canvas.blocks[current.block];
    if (current.sub) block.sub = [...(block.sub ?? []), line];
    else block.items.push(line);
  }

  const report: ImportReport = {
    paragraphs: paragraphs.length,
    unplaced: [],
    meta: metaSeen,
    mappedHeadings,
    warnings,
    blocks: BLOCK_IDS.map((id) => ({
      id,
      label: canvas.blocks[id].heading,
      items: canvas.blocks[id].items.length,
      sub: (canvas.blocks[id].sub ?? []).length,
    })),
    sections: canvas.sections.map((section) => ({
      heading: section.heading,
      lines: section.lines.length,
    })),
  };

  return {
    canvas,
    report,
    pkg,
    numbering,
    existingRevisions: readExistingRevisions(pkg),
    comments: readComments(pkg),
  };
}

/** `Label: value` metadata lines above the canvas table. */
function applyDocxMeta(canvas: LeanCanvas, text: string): string[] {
  // Only the string-valued metadata fields; the *Src fields hold provenance.
  type MetaTextKey = "product" | "date" | "version" | "owner";
  const pairs: [RegExp, MetaTextKey][] = [
    [/^product\s*(?:\/|&|and)?\s*(?:name)?\s*:\s*/i, "product"],
    [/^(?:date|as\s*of)\s*:\s*/i, "date"],
    [/^version\s*:\s*/i, "version"],
    [/^(?:owner|author|prepared\s*by)\s*:\s*/i, "owner"],
  ];
  for (const [pattern, key] of pairs) {
    if (pattern.test(text)) {
      canvas.meta[key] = text.replace(pattern, "").trim();
      return [key];
    }
  }
  return [];
}

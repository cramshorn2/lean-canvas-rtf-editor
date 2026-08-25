import { BLOCK_IDS, headingLines, type LeanCanvas, type Line, lineGutter } from "../rtf/canvas";
import { type NumberingTable, numIdForKind } from "./numbering";
import { type DocxPackage, clonePackage, readPart, writePackage, writePart } from "./package";
import { escapeXml } from "./xml";

export type TrackedChangeOptions = {
  /** Author recorded on every revision written into the package. */
  author: string;
  /** ISO timestamp recorded on every revision. */
  date: string;
  /** When false the document is written clean, with edits applied directly. */
  track: boolean;
};

/**
 * Every editable line of the canvas, in document order: block content, trailing
 * section content, and the headings and header metadata around them.
 */
export function allLines(canvas: LeanCanvas): Line[] {
  const out: Line[] = [...headingLines(canvas)];
  for (const id of BLOCK_IDS) {
    out.push(...canvas.blocks[id].items, ...(canvas.blocks[id].sub ?? []));
  }
  for (const section of canvas.sections) out.push(...section.lines);
  return out;
}

/** Containers, so a new line can be anchored next to its neighbours. */
function containers(canvas: LeanCanvas): Line[][] {
  const out: Line[][] = [];
  for (const id of BLOCK_IDS) {
    out.push(canvas.blocks[id].items);
    const sub = canvas.blocks[id].sub;
    if (sub) out.push(sub);
  }
  for (const section of canvas.sections) out.push(section.lines);
  return out;
}

type ParagraphSpan = {
  /** Offset of `<w:p`. */
  start: number;
  /** Offset just past `</w:p>`. */
  end: number;
  /** Offset just past the opening `<w:p ...>` tag. */
  innerStart: number;
  /** Offset of `</w:p>`. */
  innerEnd: number;
};

/**
 * Locate every `w:p` element in document order. Paragraphs never nest in the
 * bodies we produce or read, so a linear scan that skips self-closing tags is
 * enough and avoids re-serializing (and thus perturbing) the whole part.
 */
export function paragraphSpans(xml: string): ParagraphSpan[] {
  const spans: ParagraphSpan[] = [];
  const open = /<w:p(\s[^>]*?)?(\/)?>/g;
  let match: RegExpExecArray | null;
  while ((match = open.exec(xml))) {
    if (match[2]) continue; // <w:p/> — an empty paragraph, nothing to edit.
    const innerStart = match.index + match[0].length;
    const close = xml.indexOf("</w:p>", innerStart);
    if (close === -1) continue;
    spans.push({
      start: match.index,
      end: close + "</w:p>".length,
      innerStart,
      innerEnd: close,
    });
    open.lastIndex = close;
  }
  return spans;
}

function splitParagraph(inner: string): { pPr: string; runs: string } {
  const open = inner.indexOf("<w:pPr");
  if (open === -1) return { pPr: "", runs: inner };
  const selfClose = /^<w:pPr(\s[^>]*?)?\/>/.exec(inner.slice(open));
  if (selfClose) {
    const end = open + selfClose[0].length;
    return { pPr: inner.slice(open, end), runs: inner.slice(end) };
  }
  const close = inner.indexOf("</w:pPr>", open);
  if (close === -1) return { pPr: "", runs: inner };
  const end = close + "</w:pPr>".length;
  return { pPr: inner.slice(open, end), runs: inner.slice(end) };
}

let revisionId = 1000;
function nextId(): string {
  revisionId += 1;
  return String(revisionId);
}

/** Reset revision numbering so repeated exports are deterministic. */
export function resetRevisionIds(): void {
  revisionId = 1000;
}

/** Extract the run properties of the first text run, so rewritten text keeps
 * the original font, size and emphasis instead of falling back to defaults. */
function baseRunProps(runs: string): string {
  const match = /<w:r(?:\s[^>]*)?>\s*(<w:rPr>[\s\S]*?<\/w:rPr>)?[\s\S]*?<w:(?:t|delText)[\s>]/.exec(
    runs,
  );
  return match?.[1] ?? "";
}

/** Merge `<w:b/>` into an existing run-properties block. */
function withBold(rPr: string): string {
  if (!rPr) return "<w:rPr><w:b/></w:rPr>";
  if (/<w:b(\s[^>]*)?\/?>/.test(rPr)) return rPr;
  return rPr.replace("<w:rPr>", "<w:rPr><w:b/>");
}

function run(text: string, bold: boolean, deleted = false, rPr = ""): string {
  if (!text) return "";
  const props = bold ? withBold(rPr) : rPr;
  const tag = deleted ? "w:delText" : "w:t";
  return `<w:r>${props}<${tag} xml:space="preserve">${escapeXml(text)}</${tag}></w:r>`;
}

/** Split a stretch of text at the bold lead-in boundary and emit its runs. */
function runsFor(
  text: string,
  offset: number,
  boldLead: number,
  deleted = false,
  rPr = "",
): string {
  const boldEnd = Math.max(0, boldLead - offset);
  if (boldEnd <= 0) return run(text, false, deleted, rPr);
  if (boldEnd >= text.length) return run(text, true, deleted, rPr);
  return (
    run(text.slice(0, boldEnd), true, deleted, rPr) +
    run(text.slice(boldEnd), false, deleted, rPr)
  );
}

function insWrap(content: string, options: TrackedChangeOptions): string {
  if (!content) return "";
  if (!options.track) return content;
  return `<w:ins w:id="${nextId()}" w:author="${escapeXml(options.author)}" w:date="${options.date}">${content}</w:ins>`;
}

function delWrap(content: string, options: TrackedChangeOptions): string {
  if (!content) return "";
  if (!options.track) return "";
  return `<w:del w:id="${nextId()}" w:author="${escapeXml(options.author)}" w:date="${options.date}">${content}</w:del>`;
}

/**
 * Runs for a paragraph whose text changed: the unchanged head and tail are kept
 * as plain runs and only the differing middle is marked as a deletion followed
 * by an insertion, which is what Word shows as an edit rather than a rewrite.
 */
function trackedRuns(
  before: string,
  after: string,
  line: Line,
  options: TrackedChangeOptions,
  rPr = "",
): string {
  let head = 0;
  const maxHead = Math.min(before.length, after.length);
  while (head < maxHead && before[head] === after[head]) head += 1;
  let tail = 0;
  while (
    tail < maxHead - head &&
    before[before.length - 1 - tail] === after[after.length - 1 - tail]
  ) {
    tail += 1;
  }
  const boldLead = line.boldLead ?? 0;
  const removed = before.slice(head, before.length - tail);
  const added = after.slice(head, after.length - tail);
  return (
    runsFor(after.slice(0, head), 0, boldLead, false, rPr) +
    delWrap(runsFor(removed, head, boldLead, true, rPr), options) +
    insWrap(runsFor(added, head, boldLead, false, rPr), options) +
    runsFor(after.slice(after.length - tail), after.length - tail, boldLead, false, rPr)
  );
}

function numPr(numbering: NumberingTable, line: Line): string {
  const numId = numIdForKind(numbering, line.list);
  if (!numId) return "";
  return `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${escapeXml(numId)}"/></w:numPr>`;
}

/** A brand new paragraph, written as a tracked insertion. */
function newParagraph(
  line: Line,
  template: string,
  numbering: NumberingTable,
  options: TrackedChangeOptions,
  rPr = "",
): string {
  const marker = options.track
    ? `<w:rPr><w:ins w:id="${nextId()}" w:author="${escapeXml(options.author)}" w:date="${options.date}"/></w:rPr>`
    : "";
  const pPr = `<w:pPr>${template}${numPr(numbering, line)}${marker}</w:pPr>`;
  // Inherit the neighbouring paragraph's run properties so a typed line looks
  // like the lines around it rather than reverting to the document default.
  const runs = insWrap(runsFor(line.text, 0, line.boldLead ?? 0, false, rPr), options);
  return `<w:p>${pPr}${runs}</w:p>`;
}

/** An existing paragraph whose line was removed, written as a tracked deletion. */
function deletedParagraph(pPr: string, runs: string, options: TrackedChangeOptions): string {
  if (!options.track) return "";
  const marker = `<w:rPr><w:del w:id="${nextId()}" w:author="${escapeXml(options.author)}" w:date="${options.date}"/></w:rPr>`;
  const withMark = pPr
    ? pPr.replace(/<\/w:pPr>$/, `${marker}</w:pPr>`).replace(/^<w:pPr(\s[^>]*?)?\/>$/, `<w:pPr>${marker}</w:pPr>`)
    : `<w:pPr>${marker}</w:pPr>`;
  // Existing text becomes delText inside a w:del wrapper.
  const asDeleted = runs
    .replace(/<w:t(\s[^>]*)?>/g, "<w:delText$1>")
    .replace(/<\/w:t>/g, "</w:delText>");
  return `<w:p>${withMark}${delWrap(asDeleted, options)}</w:p>`;
}

/** A style template for new list paragraphs, borrowed from a sibling paragraph. */
function pPrTemplate(pPr: string): string {
  const inner = pPr.replace(/^<w:pPr(\s[^>]*?)?>/, "").replace(/<\/w:pPr>$/, "");
  // Drop numbering and revision marks; those are set per new paragraph.
  return inner
    .replace(/<w:numPr>[\s\S]*?<\/w:numPr>/g, "")
    .replace(/<w:rPr>[\s\S]*?<\/w:rPr>/g, "")
    .replace(/<w:numPr(\s[^>]*?)?\/>/g, "");
}

export type DocxWriteInput = {
  /** The package the canvas was imported from. */
  pkg: DocxPackage;
  numbering: NumberingTable;
  /** The canvas exactly as imported, used as the change-tracking baseline. */
  baseline: LeanCanvas;
  /** The canvas as edited on screen. */
  canvas: LeanCanvas;
  options: TrackedChangeOptions;
};

/**
 * Write the edited canvas back into the original .docx.
 *
 * Only `word/document.xml` is touched, and inside it only paragraphs whose text
 * actually changed. Untouched paragraphs keep their original bytes, so styles,
 * tables, section setup, fonts and existing revisions all survive.
 */
export function serializeDocx(input: DocxWriteInput): Uint8Array {
  const { pkg, numbering, baseline, canvas, options } = input;
  const xml = readPart(pkg, "word/document.xml");
  if (!xml) throw new Error("The Word document is missing its main part.");

  resetRevisionIds();
  const spans = paragraphSpans(xml);
  const baselineText = new Map<number, string>();
  for (const line of allLines(baseline)) {
    if (line.src !== undefined) baselineText.set(line.src, line.text);
  }

  const current = new Map<number, Line>();
  const insertions = new Map<number, { lines: Line[]; before: boolean }>();

  for (const container of containers(canvas)) {
    let lastSrc: number | null = null;
    const pending: Line[] = [];
    const firstSrc = container.find((line) => line.src !== undefined)?.src ?? null;
    for (const line of container) {
      if (line.src !== undefined) {
        current.set(line.src, line);
        if (pending.length) {
          // Lines typed above the first surviving line anchor before it.
          const anchor = lastSrc ?? line.src;
          const entry = insertions.get(anchor) ?? { lines: [], before: lastSrc === null };
          entry.lines.push(...pending);
          insertions.set(anchor, entry);
          pending.length = 0;
        }
        lastSrc = line.src;
        continue;
      }
      if (!line.text.trim()) continue;
      if (lastSrc === null) pending.push(line);
      else {
        const entry = insertions.get(lastSrc) ?? { lines: [], before: false };
        entry.lines.push(line);
        insertions.set(lastSrc, entry);
      }
    }
    if (pending.length && firstSrc !== null) {
      const entry = insertions.get(firstSrc) ?? { lines: [], before: true };
      entry.lines.push(...pending);
      insertions.set(firstSrc, entry);
    }
  }

  // Headings and metadata live in fixed paragraphs: they can be edited in
  // place, but never inserted or removed, so they only join `current`.
  for (const line of headingLines(canvas)) {
    if (line.src !== undefined) current.set(line.src, line);
  }

  let out = "";
  let cursor = 0;
  for (const [index, span] of spans.entries()) {
    const baseText = baselineText.get(index);
    const insertion = insertions.get(index);
    const line = current.get(index);
    const isTracked = baseText !== undefined;
    if (!isTracked && !insertion) continue;

    out += xml.slice(cursor, span.start);
    const inner = xml.slice(span.innerStart, span.innerEnd);
    const { pPr, runs } = splitParagraph(inner);
    const template = pPrTemplate(pPr);
    const rPr = baseRunProps(runs);

    const before = insertion?.before
      ? insertion.lines.map((l) => newParagraph(l, template, numbering, options, rPr)).join("")
      : "";
    const after = insertion && !insertion.before
      ? insertion.lines.map((l) => newParagraph(l, template, numbering, options, rPr)).join("")
      : "";

    let self: string;
    if (!isTracked) {
      self = xml.slice(span.start, span.end);
    } else if (!line || !line.text.trim()) {
      self = deletedParagraph(pPr, runs, options);
    } else if (line.text === baseText) {
      self = xml.slice(span.start, span.end);
    } else {
      self = `<w:p>${pPr}${trackedRuns(baseText, line.text, line, options, rPr)}</w:p>`;
    }

    out += before + self + after;
    cursor = span.end;
  }
  out += xml.slice(cursor);

  const next = clonePackage(pkg);
  writePart(next, "word/document.xml", out);
  return writePackage(next);
}

/** Human-readable summary of the edits relative to the imported baseline. */
export type ChangeSummary = {
  added: number;
  removed: number;
  modified: number;
};

export function summarizeChanges(baseline: LeanCanvas, canvas: LeanCanvas): ChangeSummary {
  const baseText = new Map<number, string>();
  for (const line of allLines(baseline)) {
    if (line.src !== undefined) baseText.set(line.src, line.text);
  }
  let added = 0;
  let modified = 0;
  const seen = new Set<number>();
  for (const line of allLines(canvas)) {
    if (line.src === undefined) {
      if (line.text.trim()) added += 1;
      continue;
    }
    seen.add(line.src);
    const before = baseText.get(line.src);
    if (before === undefined) continue;
    if (!line.text.trim()) continue;
    if (line.text !== before) modified += 1;
  }
  let removed = 0;
  for (const [src] of baseText) {
    if (!seen.has(src)) removed += 1;
  }
  for (const line of allLines(canvas)) {
    if (line.src !== undefined && !line.text.trim() && baseText.has(line.src)) removed += 1;
  }
  return { added, removed, modified };
}

/** Marker glyph shown in the editor gutter, mirroring the RTF writer. */
export { lineGutter };

import {
  BLOCK_IDS,
  type BlockId,
  type CanvasSection,
  type LeanCanvas,
  emptyCanvas,
  lineFromRaw,
  looksLikeBlockHeading,
  matchBlockHeading,
  matchSubHeading,
} from "./canvas";

export type RtfParagraph = {
  /** Full plain text of the paragraph. */
  text: string;
  /** Text that was emitted inside a bold run. */
  boldText: string;
  /** True when the whole paragraph was bold (i.e. a heading). */
  isHeading: boolean;
};

export type ImportReport = {
  /** Total decoded paragraphs in the uploaded document. */
  paragraphs: number;
  /** Lines placed into each canvas block (including its sub box). */
  blocks: { id: BlockId; label: string; items: number; sub: number }[];
  /** Trailing sections kept verbatim below the canvas. */
  sections: { heading: string; lines: number }[];
  /** Header metadata fields that were recognised. */
  meta: string[];
  /** Source headings recognised and mapped into canvas blocks. */
  mappedHeadings: { heading: string; destination: string }[];
  /** Probable Lean Canvas headings that were not mapped into a block. */
  warnings: string[];
  /** Paragraphs that could not be placed anywhere (should stay empty). */
  unplaced: string[];
};

const SKIPPED_DESTINATIONS = new Set([
  "fonttbl",
  "colortbl",
  "stylesheet",
  "info",
  "listtable",
  "listoverridetable",
  "generator",
  "pict",
  "header",
  "footer",
  "*",
]);

type State = { bold: boolean; skip: boolean; uc: number };

export function isRtf(source: string): boolean {
  return /^\s*\{\s*\\rtf/i.test(source);
}

/** Decode an RTF document into a flat list of plain-text paragraphs. */
export function rtfToParagraphs(source: string): RtfParagraph[] {
  const paragraphs: RtfParagraph[] = [];
  let plain = "";
  let bold = "";
  const stack: State[] = [];
  let state: State = { bold: false, skip: false, uc: 1 };

  const pushChars = (chars: string) => {
    if (state.skip) return;
    plain += chars;
    if (state.bold) bold += chars;
  };

  const endParagraph = () => {
    const text = cleanText(plain);
    const boldText = cleanText(bold);
    if (text) {
      paragraphs.push({
        text,
        boldText,
        isHeading: boldText.length > 0 && boldText.replace(/\s+/g, "") === text.replace(/\s+/g, ""),
      });
    }
    plain = "";
    bold = "";
  };

  let i = 0;
  while (i < source.length) {
    const ch = source[i];

    if (ch === "{") {
      stack.push({ ...state });
      i += 1;
      continue;
    }
    if (ch === "}") {
      const prev = stack.pop();
      state = prev ?? { bold: false, skip: false, uc: 1 };
      i += 1;
      continue;
    }
    if (ch === "\\") {
      const next = source[i + 1];
      if (next === undefined) break;

      // Escaped literal characters
      if (next === "\\" || next === "{" || next === "}") {
        pushChars(next);
        i += 2;
        continue;
      }
      // Hex escape \'hh
      if (next === "'") {
        const hex = source.slice(i + 2, i + 4);
        const code = Number.parseInt(hex, 16);
        if (!Number.isNaN(code)) pushChars(cp1252(code));
        i += 4;
        continue;
      }
      if (next === "*") {
        state.skip = true;
        i += 2;
        continue;
      }
      if (next === "~") {
        pushChars(" ");
        i += 2;
        continue;
      }
      if (next === "-" || next === "_") {
        i += 2;
        continue;
      }
      if (next === "\n" || next === "\r") {
        endParagraph();
        i += 2;
        continue;
      }

      // Control word
      const match = /^\\([a-zA-Z]+)(-?\d+)? ?/.exec(source.slice(i));
      if (!match) {
        i += 1;
        continue;
      }
      const word = match[1] ?? "";
      const param = match[2] == null ? undefined : Number.parseInt(match[2], 10);
      i += match[0].length;

      switch (word) {
        case "par":
        case "cell":
        case "row":
        case "sect":
        case "line":
          endParagraph();
          break;
        case "tab":
          pushChars("\t");
          break;
        case "b":
          state.bold = param !== 0;
          break;
        case "pard":
        case "plain":
          state.bold = false;
          break;
        case "uc":
          if (param !== undefined && param >= 0) state.uc = param;
          break;
        case "u": {
          if (param !== undefined) {
            const code = param < 0 ? param + 65536 : param;
            pushChars(String.fromCharCode(code));
          }
          // Skip the ANSI fallback characters that follow (\uc count).
          let skipped = 0;
          while (skipped < state.uc && i < source.length) {
            if (source[i] === "\\" && source[i + 1] === "'") i += 4;
            else i += 1;
            skipped += 1;
          }
          break;
        }

        default:
          if (SKIPPED_DESTINATIONS.has(word.toLowerCase())) state.skip = true;
          break;
      }
      continue;
    }

    if (ch === "\n" || ch === "\r") {
      i += 1;
      continue;
    }

    pushChars(ch ?? "");
    i += 1;
  }
  endParagraph();
  return paragraphs;
}

function cleanText(value: string): string {
  return value.replace(/\t/g, " ").replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
}

const CP1252_HIGH: Record<number, string> = {
  0x80: "\u20ac",
  0x82: "\u201a",
  0x83: "\u0192",
  0x84: "\u201e",
  0x85: "\u2026",
  0x86: "\u2020",
  0x87: "\u2021",
  0x88: "\u02c6",
  0x89: "\u2030",
  0x8a: "\u0160",
  0x8b: "\u2039",
  0x8c: "\u0152",
  0x8e: "\u017d",
  0x91: "\u2018",
  0x92: "\u2019",
  0x93: "\u201c",
  0x94: "\u201d",
  0x95: "\u2022",
  0x96: "\u2013",
  0x97: "\u2014",
  0x98: "\u02dc",
  0x99: "\u2122",
  0x9a: "\u0161",
  0x9b: "\u203a",
  0x9c: "\u0153",
  0x9e: "\u017e",
  0x9f: "\u0178",
};

function cp1252(code: number): string {
  return CP1252_HIGH[code] ?? String.fromCharCode(code);
}

const META_LABELS = ["product", "date", "version", "owner"] as const;

export type ParseResult = { canvas: LeanCanvas; report: ImportReport };

/**
 * Turn an uploaded RTF document into an editable Lean Canvas.
 *
 * Content is never rewritten: each paragraph is stored verbatim (including any
 * "1." or bullet marker) in the block, sub box or section it belongs to.
 */
export function parseLeanCanvasRtfWithReport(source: string): ParseResult {
  const paragraphs = rtfToParagraphs(source);
  const canvas = emptyCanvas();
  const unplaced: string[] = [];
  const metaSeen: string[] = [];
  const mappedHeadings: ImportReport["mappedHeadings"] = [];
  const warnings: string[] = [];

  type Target =
    | { kind: "block"; block: BlockId; sub: boolean }
    | { kind: "section"; section: CanvasSection };
  type Phase = "meta" | "blocks" | "sections";

  const st: { target: Target | null; phase: Phase } = { target: null, phase: "meta" };
  let titleTaken = false;

  /**
   * Open a trailing section. `enterSections` is false for stray text found
   * above the canvas table: it is kept verbatim in its own section while the
   * importer stays in the meta phase, so later block headings still map.
   */
  const openSection = (heading: string, enterSections = true): CanvasSection => {
    const section: CanvasSection = { heading, lines: [] };
    canvas.sections.push(section);
    if (enterSections) st.phase = "sections";
    st.target = { kind: "section", section };
    return section;
  };

  for (const paragraph of paragraphs) {
    const { text, isHeading } = paragraph;

    if (isHeading) {
      const blockId = matchBlockHeading(text);
      if (blockId) {
        canvas.blocks[blockId].heading = text;
        st.phase = "blocks";
        st.target = { kind: "block", block: blockId, sub: false };
        mappedHeadings.push({ heading: text, destination: blockId });
        continue;
      }
      const subId = matchSubHeading(text);
      if (subId) {
        canvas.blocks[subId].subHeading = text;
        st.phase = "blocks";
        st.target = { kind: "block", block: subId, sub: true };
        mappedHeadings.push({ heading: text, destination: `${subId} sub` });
        continue;
      }
      if (st.phase === "meta" && !titleTaken) {
        canvas.meta.title = text;
        titleTaken = true;
        st.target = null;
        continue;
      }
      if (looksLikeBlockHeading(text)) {
        warnings.push(`Heading was not mapped to a Lean Canvas block: ${text}`);
      }
      // Any other bold heading starts (or continues into) the trailing sections.
      openSection(text);
      continue;
    }

    // Header metadata such as "Product: X  Date: Y  Version: Z  Owner: W"
    if (st.phase === "meta" && /(\bproduct|\bdate|\bversion|\bowner)\s*:/i.test(text)) {
      metaSeen.push(...applyMeta(canvas, text));
      continue;
    }

    if (st.phase === "meta" && !canvas.meta.subtitle && !st.target) {
      canvas.meta.subtitle = text;
      continue;
    }

    const target = st.target;
    // RTF carries list markers as literal characters, so move any marker out of
    // the text and into structure. The glyph/label is kept verbatim.
    const line = lineFromRaw(text);
    if (!target) {
      // Body text with no heading yet: keep it in an untitled section.
      openSection("", st.phase !== "meta").lines.push(line);
      continue;
    }

    if (target.kind === "section") {
      target.section.lines.push(line);
      continue;
    }

    const block = canvas.blocks[target.block];
    if (target.sub) block.sub = [...(block.sub ?? []), line];
    else block.items.push(line);
  }

  if (!titleTaken && canvas.meta.subtitle && st.phase === "meta") {
    canvas.meta.title = canvas.meta.subtitle;
    canvas.meta.subtitle = "";
  }

  const report: ImportReport = {
    paragraphs: paragraphs.length,
    blocks: BLOCK_IDS.map((id) => ({
      id,
      label: id,
      items: canvas.blocks[id].items.length,
      sub: (canvas.blocks[id].sub ?? []).length,
    })),
    sections: canvas.sections.map((section) => ({
      heading: section.heading,
      lines: section.lines.length,
    })),
    meta: metaSeen,
    mappedHeadings,
    warnings,
    unplaced,
  };

  return { canvas, report };
}

export function parseLeanCanvasRtf(source: string): LeanCanvas {
  return parseLeanCanvasRtfWithReport(source).canvas;
}

function applyMeta(canvas: LeanCanvas, text: string): string[] {
  const pattern = /\b(product|date|version|owner)\s*:\s*/gi;
  const hits: { label: string; start: number; end: number }[] = [];
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(text)) !== null) {
    hits.push({
      label: (match[1] ?? "").toLowerCase(),
      start: match.index,
      end: match.index + match[0].length,
    });
  }
  const applied: string[] = [];
  hits.forEach((hit, index) => {
    const stop = hits[index + 1]?.start ?? text.length;
    const value = text.slice(hit.end, stop).trim();
    const label = hit.label as (typeof META_LABELS)[number];
    if (META_LABELS.includes(label)) {
      canvas.meta[label] = value;
      applied.push(label);
    }
  });
  return applied;
}

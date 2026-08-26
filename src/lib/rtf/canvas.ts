export const BLOCK_IDS = [
  "problem",
  "solution",
  "uvp",
  "unfairAdvantage",
  "customerSegments",
  "keyMetrics",
  "channels",
  "costStructure",
  "revenueStreams",
] as const;

export type BlockId = (typeof BLOCK_IDS)[number];

export type ListKind = "none" | "bullet" | "number";

/**
 * One line inside a block or a trailing section.
 *
 * `text` holds the line content WITHOUT any list marker. Whether the line is a
 * bullet or a numbered item is held structurally in `list`. This lets a source
 * that uses real list formatting (Word numbering, RTF \ls) round-trip without
 * inventing "1." or "•" characters that were never in the source text, and lets
 * a source that used literal marker characters keep them verbatim via `glyph`.
 */
export type Line = {
  text: string;
  list: ListKind;
  /** Bullet glyph or number label seen in the source, re-emitted verbatim. */
  glyph?: string | undefined;
  /** Length of a leading bold run, in characters (a bold lead-in). */
  boldLead?: number | undefined;
  /**
   * Index of the source `w:p` this line came from, for .docx imports. Export
   * edits that paragraph in place so every style, field and property in the
   * original package survives the round-trip; lines without `src` are new and
   * are written as tracked insertions.
   */
  src?: number | undefined;
};

export type Block = {
  /** The exact heading text used for this block in the source document. */
  heading: string;
  /** Index of the source `w:p` the heading came from, for .docx imports. */
  headingSrc?: number | undefined;
  /** Index of the source `w:p` the secondary heading came from. */
  subHeadingSrc?: number | undefined;
  /** One entry per line/bullet in the block. */
  items: Line[];
  /** The exact secondary heading text used in the source document. */
  subHeading?: string | undefined;
  /** Optional secondary box (e.g. "Existing alternatives"). */
  sub?: Line[] | undefined;
};

export type CanvasMeta = {
  title: string;
  subtitle: string;
  /** Index of the source `w:p` the title came from, for .docx imports. */
  titleSrc?: number | undefined;
  /** Index of the source `w:p` the subtitle came from. */
  subtitleSrc?: number | undefined;
  product: string;
  date: string;
  version: string;
  owner: string;
};

/** A trailing section of the document (heading + its lines). */
export type CanvasSection = {
  heading: string;
  /** Index of the source `w:p` the heading came from, for .docx imports. */
  headingSrc?: number | undefined;
  lines: Line[];
};

export type LeanCanvas = {
  meta: CanvasMeta;
  blocks: Record<BlockId, Block>;
  sections: CanvasSection[];
};

/** Marker style detected on a raw text line. */
export type LineMarker =
  | { kind: "bullet"; glyph: string; body: string }
  | { kind: "number"; label: string; body: string }
  | { kind: "plain" };

const BULLET_RE = /^([\u2022\u2023\u25aa\u25cf\u25cb\u00b7\u2043*\u2013\u2014-])[ \t]+(.*)$/;
const NUMBER_RE = /^(\d+[.)])[ \t]+(.*)$/;

export function detectMarker(line: string): LineMarker {
  const bullet = BULLET_RE.exec(line);
  if (bullet) return { kind: "bullet", glyph: bullet[1] ?? "\u2022", body: bullet[2] ?? "" };
  const number = NUMBER_RE.exec(line);
  if (number) return { kind: "number", label: number[1] ?? "", body: number[2] ?? "" };
  return { kind: "plain" };
}

/** A plain, non-list line. */
export function plainLine(text: string): Line {
  return { text, list: "none" };
}

/**
 * Build a Line from a raw text line, moving any literal leading marker out of
 * the text and into structure. Nothing is dropped: the exact glyph or number
 * label is retained so it can be written back unchanged.
 */
export function lineFromRaw(raw: string): Line {
  const marker = detectMarker(raw);
  if (marker.kind === "bullet") {
    return { text: marker.body, list: "bullet", glyph: marker.glyph };
  }
  if (marker.kind === "number") {
    return { text: marker.body, list: "number", glyph: marker.label };
  }
  return { text: raw, list: "none" };
}

export function linesFromRaw(raws: string[]): Line[] {
  return raws.map(lineFromRaw);
}

/** Render a Line back to a single raw text line, marker included. */
export function lineToRaw(line: Line, index = 0): string {
  if (line.list === "bullet") return `${line.glyph ?? "\u2022"} ${line.text}`;
  if (line.list === "number") return `${line.glyph ?? `${index + 1}.`} ${line.text}`;
  return line.text;
}

export function linesToRaw(lines: Line[]): string[] {
  return lines.map((line, i) => lineToRaw(line, i));
}

/** The marker shown in the editor gutter for a line, or null when plain. */
export function lineGutter(lines: Line[], index: number): string | null {
  const line = lines[index];
  if (!line) return null;
  if (line.list === "bullet") return line.glyph ?? "\u2022";
  if (line.list !== "number") return null;
  // Ordered lists renumber from the start of the current run of numbered items.
  let start = index;
  while (start > 0 && lines[start - 1]?.list === "number") start -= 1;
  return `${index - start + 1}.`;
}

/** Coerce unknown persisted/legacy line data into structured Lines. */
export function coerceLines(input: unknown): Line[] {
  if (!Array.isArray(input)) return [];
  return input.flatMap((entry): Line[] => {
    if (typeof entry === "string") return [lineFromRaw(entry)];
    if (!entry || typeof entry !== "object") return [];
    const candidate = entry as Partial<Line>;
    if (typeof candidate.text !== "string") return [];
    const list: ListKind =
      candidate.list === "bullet" || candidate.list === "number" ? candidate.list : "none";
    const line: Line = { text: candidate.text, list };
    if (typeof candidate.glyph === "string") line.glyph = candidate.glyph;
    if (typeof candidate.boldLead === "number") line.boldLead = candidate.boldLead;
    // Provenance must survive an autosave round-trip or a reload would turn
    // every imported line into a tracked insertion on the next export.
    if (typeof candidate.src === "number") line.src = candidate.src;
    return [line];
  });
}

type BlockSpec = {
  id: BlockId;
  number: number;
  label: string;
  /** Alternative headings accepted when parsing an uploaded file. */
  aliases: string[];
  subLabel?: string | undefined;
  placeholder: string;
  subPlaceholder?: string | undefined;
};

export const BLOCK_SPECS: Record<BlockId, BlockSpec> = {
  problem: {
    id: "problem",
    number: 1,
    label: "Problem",
    aliases: ["problem", "problems", "top 3 problems"],
    subLabel: "Existing alternatives",
    placeholder: "List the top 1-3 problems worth solving.",
    subPlaceholder: "How are these problems solved today?",
  },
  customerSegments: {
    id: "customerSegments",
    number: 2,
    label: "Customer Segments",
    aliases: ["customer segments", "customer segment", "customers"],
    subLabel: "Early adopters",
    placeholder: "Who has this problem?",
    subPlaceholder: "Characteristics of your ideal first customers.",
  },
  uvp: {
    id: "uvp",
    number: 3,
    label: "Unique Value Proposition",
    aliases: ["unique value proposition", "uvp", "value proposition"],
    subLabel: "High-level concept",
    placeholder: "A single, clear, compelling message.",
    subPlaceholder: "The X for Y analogy.",
  },
  solution: {
    id: "solution",
    number: 4,
    label: "Solution",
    aliases: ["solution", "solutions"],
    placeholder: "The smallest thing that solves each problem.",
  },
  channels: {
    id: "channels",
    number: 5,
    label: "Channels",
    aliases: ["channels", "channel"],
    placeholder: "Your paths to customers.",
  },
  revenueStreams: {
    id: "revenueStreams",
    number: 6,
    label: "Revenue Streams",
    aliases: ["revenue streams", "revenue", "revenue stream"],
    placeholder: "How you make money.",
  },
  costStructure: {
    id: "costStructure",
    number: 7,
    label: "Cost Structure",
    aliases: ["cost structure", "costs"],
    placeholder: "What it costs to operate.",
  },
  keyMetrics: {
    id: "keyMetrics",
    number: 8,
    label: "Key Metrics",
    aliases: ["key metrics", "metrics"],
    placeholder: "The few numbers that tell you how you're doing.",
  },
  unfairAdvantage: {
    id: "unfairAdvantage",
    number: 9,
    label: "Unfair Advantage",
    aliases: ["unfair advantage", "competitive advantage", "unfair advantages"],
    placeholder: "Something that can't easily be copied or bought.",
  },
};

export function emptyCanvas(): LeanCanvas {
  const blocks = {} as Record<BlockId, Block>;
  for (const id of BLOCK_IDS) {
    const spec = BLOCK_SPECS[id];
    blocks[id] = {
      heading: `${spec.number}. ${spec.label}`,
      items: [],
      subHeading: spec.subLabel,
      sub: spec.subLabel ? [] : undefined,
    };
  }
  return {
    meta: {
      title: "Lean Canvas",
      subtitle: "",
      product: "",
      date: "",
      version: "",
      owner: "",
    },
    blocks,
    sections: [],
  };
}

function headingParts(text: string): { number: number | null; key: string } {
  const trimmed = text.trim();
  const numbered = /^(\d+)\s*[.):-]?\s*(.*)$/.exec(trimmed);
  const key = (numbered?.[2] ?? trimmed)
    .toLowerCase()
    .replace(/[:.]\s*$/, "")
    .replace(/\s+/g, " ")
    .trim();
  const rawNumber = numbered?.[1];
  return { number: rawNumber ? Number.parseInt(rawNumber, 10) : null, key };
}

export function normalizeHeading(text: string): string {
  return headingParts(text).key;
}

function headingStartsWithAlias(key: string, alias: string): boolean {
  if (key === alias) return true;
  if (!key.startsWith(alias)) return false;
  const next = key.slice(alias.length).trimStart().charAt(0);
  return next === "" || "[(:.—–-/".includes(next);
}

export function matchBlockHeading(text: string): BlockId | null {
  const { number, key } = headingParts(text);
  if (!key) return null;
  for (const id of BLOCK_IDS) {
    const spec = BLOCK_SPECS[id];
    if (number !== null && number !== spec.number) continue;
    if (spec.aliases.some((alias) => headingStartsWithAlias(key, alias))) return id;
  }
  return null;
}

export function looksLikeBlockHeading(text: string): boolean {
  const { number, key } = headingParts(text);
  if (number === null || !key) return false;
  return BLOCK_IDS.some((id) => number === BLOCK_SPECS[id].number);
}

export function matchSubHeading(text: string): BlockId | null {
  const key = normalizeHeading(text);
  for (const id of BLOCK_IDS) {
    const sub = BLOCK_SPECS[id].subLabel;
    if (sub && headingStartsWithAlias(key, normalizeHeading(sub))) return id;
  }
  return null;
}

/**
 * Migrate a previously autosaved draft. Handles both the old flat `notes` array
 * and the older `string[]` line format, which is coerced into structured Lines.
 */
export function migrateCanvas(input: unknown): LeanCanvas | null {
  if (!input || typeof input !== "object") return null;
  const candidate = input as Partial<LeanCanvas> & { notes?: unknown };
  if (!candidate.blocks) return null;
  const base = emptyCanvas();
  const rawSections = Array.isArray(candidate.sections) ? candidate.sections : [];
  const canvas: LeanCanvas = {
    meta: { ...base.meta, ...(candidate.meta ?? {}) },
    blocks: base.blocks,
    sections: rawSections.flatMap((section): CanvasSection[] => {
      if (!section || typeof section !== "object") return [];
      const entry = section as { heading?: unknown; lines?: unknown };
      return [
        {
          heading: typeof entry.heading === "string" ? entry.heading : "",
          lines: coerceLines(entry.lines),
        },
      ];
    }),
  };
  for (const id of BLOCK_IDS) {
    const block = (candidate.blocks as Record<string, Block | undefined>)[id];
    const spec = BLOCK_SPECS[id];
    canvas.blocks[id] = {
      heading: typeof block?.heading === "string" ? block.heading : `${spec.number}. ${spec.label}`,
      items: coerceLines(block?.items),
      subHeading: typeof block?.subHeading === "string" ? block.subHeading : spec.subLabel,
      sub: spec.subLabel ? coerceLines(block?.sub) : undefined,
    };
  }
  if (!canvas.sections.length && Array.isArray(candidate.notes) && candidate.notes.length) {
    canvas.sections = [{ heading: "Notes", lines: coerceLines(candidate.notes) }];
  }
  return canvas;
}

/**
 * Headings and header metadata as Lines, so a .docx export can track edits to
 * them exactly like edits to block content. Only entries that came from a
 * source paragraph are included; there is nowhere to write the others back to.
 */
export function headingLines(canvas: LeanCanvas): Line[] {
  const out: Line[] = [];
  const add = (text: string, src: number | undefined): void => {
    if (src !== undefined) out.push({ text, list: "none", src });
  };
  add(canvas.meta.title, canvas.meta.titleSrc);
  add(canvas.meta.subtitle, canvas.meta.subtitleSrc);
  for (const id of BLOCK_IDS) {
    const block = canvas.blocks[id];
    add(block.heading, block.headingSrc);
    if (block.subHeading !== undefined) add(block.subHeading, block.subHeadingSrc);
  }
  for (const section of canvas.sections) add(section.heading, section.headingSrc);
  return out;
}

/**
 * Give every line and heading a source id where the parser did not record one.
 * RTF has no paragraph indices, so this is what lets an RTF import be diffed on
 * screen exactly like a .docx import. Ids already present (from .docx) are kept.
 */
export function assignLineIds(canvas: LeanCanvas): LeanCanvas {
  let next = 1;
  const id = (): number => next++;
  if (canvas.meta.titleSrc === undefined) canvas.meta.titleSrc = id();
  if (canvas.meta.subtitleSrc === undefined) canvas.meta.subtitleSrc = id();
  for (const blockId of BLOCK_IDS) {
    const block = canvas.blocks[blockId];
    if (block.headingSrc === undefined) block.headingSrc = id();
    if (block.subHeading !== undefined && block.subHeadingSrc === undefined) {
      block.subHeadingSrc = id();
    }
    for (const line of block.items) if (line.src === undefined) line.src = id();
    for (const line of block.sub ?? []) if (line.src === undefined) line.src = id();
  }
  for (const section of canvas.sections) {
    if (section.headingSrc === undefined) section.headingSrc = id();
    for (const line of section.lines) if (line.src === undefined) line.src = id();
  }
  return canvas;
}

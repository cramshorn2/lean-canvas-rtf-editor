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

export type Block = {
  /** The exact heading text used for this block in the source document. */
  heading: string;
  /**
   * One entry per line/bullet in the block, stored verbatim as it appeared in the
   * source document — including any leading "1." or "•" marker.
   */
  items: string[];
  /** The exact secondary heading text used in the source document. */
  subHeading?: string | undefined;
  /** Optional secondary box (e.g. "Existing alternatives"), also verbatim. */
  sub?: string[] | undefined;
};

export type CanvasMeta = {
  title: string;
  subtitle: string;
  product: string;
  date: string;
  version: string;
  owner: string;
};

/** A trailing section of the document (heading + its verbatim lines). */
export type CanvasSection = {
  heading: string;
  lines: string[];
};

export type LeanCanvas = {
  meta: CanvasMeta;
  blocks: Record<BlockId, Block>;
  sections: CanvasSection[];
};

/** Marker style detected on a line, used only when writing RTF back out. */
export type LineMarker =
  | { kind: "bullet"; glyph: string; body: string }
  | { kind: "number"; label: string; body: string }
  | { kind: "plain" };

const BULLET_RE = /^([\u2022\u2023\u25aa\u25cf\u00b7*\u2013\u2014-])[ \t]+(.*)$/;
const NUMBER_RE = /^(\d+[.)])[ \t]+(.*)$/;

export function detectMarker(line: string): LineMarker {
  const bullet = BULLET_RE.exec(line);
  if (bullet) return { kind: "bullet", glyph: bullet[1] ?? "\u2022", body: bullet[2] ?? "" };
  const number = NUMBER_RE.exec(line);
  if (number) return { kind: "number", label: number[1] ?? "", body: number[2] ?? "" };
  return { kind: "plain" };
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

/** Migrate a previously autosaved draft that used the old flat `notes` array. */
export function migrateCanvas(input: unknown): LeanCanvas | null {
  if (!input || typeof input !== "object") return null;
  const candidate = input as Partial<LeanCanvas> & { notes?: unknown };
  if (!candidate.blocks) return null;
  const base = emptyCanvas();
  const canvas: LeanCanvas = {
    meta: { ...base.meta, ...(candidate.meta ?? {}) },
    blocks: base.blocks,
    sections: Array.isArray(candidate.sections) ? (candidate.sections as CanvasSection[]) : [],
  };
  for (const id of BLOCK_IDS) {
    const block = (candidate.blocks as Record<string, Block | undefined>)[id];
    const spec = BLOCK_SPECS[id];
    canvas.blocks[id] = {
      heading: typeof block?.heading === "string" ? block.heading : `${spec.number}. ${spec.label}`,
      items: Array.isArray(block?.items) ? block.items : [],
      subHeading:
        typeof block?.subHeading === "string"
          ? block.subHeading
          : spec.subLabel,
      sub: spec.subLabel ? (Array.isArray(block?.sub) ? block.sub : []) : undefined,
    };
  }
  if (!canvas.sections.length && Array.isArray(candidate.notes) && candidate.notes.length) {
    canvas.sections = [{ heading: "Notes", lines: candidate.notes as string[] }];
  }
  return canvas;
}

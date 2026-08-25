import {
  BLOCK_SPECS,
  type BlockId,
  type LeanCanvas,
  type Line,
  lineGutter,
} from "./canvas";

function esc(value: string): string {
  let out = "";
  for (const ch of value) {
    const code = ch.codePointAt(0);
    if (code === undefined) continue;
    if (ch === "\\") out += "\\\\";
    else if (ch === "{") out += "\\{";
    else if (ch === "}") out += "\\}";
    else if (code < 128) out += ch;
    else if (code <= 0xffff) out += `\\u${code}?`;
    else {
      // Surrogate pair for astral characters
      const v = code - 0x10000;
      out += `\\u${0xd800 + (v >> 10)}?\\u${0xdc00 + (v & 0x3ff)}?`;
    }
  }
  return out;
}

const CELL_PAD =
  "\\clbrdrt\\brdrs\\brdrw15\\clbrdrl\\brdrs\\brdrw15\\clbrdrb\\brdrs\\brdrw15\\clbrdrr\\brdrs\\brdrw15\\clvertalt\\clpadl80\\clpadr80\\clpadt80\\clpadb80";

/**
 * Named paragraph styles written into the RTF stylesheet so that word
 * processors show real styles ("Canvas Block Heading", "Canvas List", ...)
 * instead of one-off direct formatting.
 */
const STYLES = {
  normal: { index: 0, name: "Normal", def: "\\sa20\\fs18" },
  title: { index: 1, name: "Canvas Title", def: "\\sa40\\b\\fs32" },
  subtitle: { index: 2, name: "Canvas Subtitle", def: "\\sa120\\fs18" },
  meta: { index: 3, name: "Canvas Meta", def: "\\sa160\\fs20" },
  blockHeading: { index: 4, name: "Canvas Block Heading", def: "\\sa40\\b\\fs18" },
  sectionHeading: { index: 5, name: "Canvas Section Heading", def: "\\sa40\\b\\fs20" },
  list: { index: 6, name: "Canvas List", def: "\\fi-200\\li240\\sa20\\fs18" },
  body: { index: 7, name: "Canvas Body", def: "\\sa20\\fs18" },
} as const;

type StyleKey = keyof typeof STYLES;

function styleSheet(): string {
  const entries = Object.values(STYLES).map((style) => {
    const based = style.index === 0 ? "" : "\\sbasedon0";
    return `{\\s${style.index}${style.def}${based}\\snext${style.index} ${style.name};}`;
  });
  return `{\\stylesheet${entries.join("")}}\n`;
}

/**
 * Real RTF list definitions. The named Canvas List paragraph style still gives
 * visual formatting, while these list tables make Word/Pages recognise bullets
 * and decimal lists as actual lists rather than plain marker text.
 */
function listTables(): string {
  return [
    "{\\listtable",
    "{\\list\\listtemplateid1200\\listhybrid",
    "{\\listlevel\\levelnfc23\\levelnfcn23\\leveljc0\\leveljcn0\\levelfollow0\\levelstartat1\\levelspace0\\levelindent0",
    "{\\leveltext\\'01\\u8226 ?;}{\\levelnumbers;}\\fi-200\\li240\\lin240}",
    "\\listid1200}",
    "{\\list\\listtemplateid1201\\listhybrid",
    "{\\listlevel\\levelnfc0\\levelnfcn0\\leveljc0\\leveljcn0\\levelfollow0\\levelstartat1\\levelspace0\\levelindent0",
    "{\\leveltext\\'02\\'00.;}{\\levelnumbers\\'01;}\\fi-200\\li240\\lin240}",
    "\\listid1201}",
    "}\n",
    "{\\listoverridetable",
    "{\\listoverride\\listid1200\\listoverridecount0\\ls1}",
    "{\\listoverride\\listid1201\\listoverridecount0\\ls2}",
    "}\n",
  ].join("");
}

/** Start a paragraph with a named style (plus \intbl inside table cells). */
function pard(key: StyleKey, inTable: boolean): string {
  const style = STYLES[key];
  return `\\pard\\plain${inTable ? "\\intbl" : ""}\\s${style.index}${style.def}`;
}

type Merge = "start" | "continue" | undefined;

function rowPrefix(height: number, widths: number[], merges: Merge[] = []): string {
  return (
    `\\trowd\\trgaph80\\trleft0\\trrh${height}` +
    widths
      .map((w, index) => {
        const merge = merges[index];
        const flag = merge === "start" ? "\\clvmgf" : merge === "continue" ? "\\clvmrg" : "";
        return `${CELL_PAD}${flag}\\cellx${w}`;
      })
      .join("")
  );
}

function heading(text: string, inTable: boolean, key: StyleKey = "blockHeading"): string {
  return `${pard(key, inTable)} ${esc(text)}\\par `;
}

/**
 * Write one stored line back out. List kind now comes from the line's structure
 * rather than being re-sniffed from its text, so the marker is reproduced from
 * `glyph` when the source had one and generated when the source used real list
 * formatting. Ordered lists renumber over their own run of numbered lines.
 */
function line(lines: Line[], index: number, inTable: boolean): string {
  const entry = lines[index];
  if (!entry) return "";
  if (entry.list === "none") {
    return `${pard("body", inTable)} ${esc(entry.text)}\\par `;
  }
  const glyph = lineGutter(lines, index) ?? "\u2022";
  const listOverride = entry.list === "bullet" ? "\\ls1" : "\\ls2";
  return `${pard("list", inTable)}${listOverride}\\ilvl0 {\\listtext ${esc(glyph)}\\tab}${esc(entry.text)}\\par `;
}

function renderLines(lines: Line[], inTable: boolean): string {
  return lines.map((_, i) => line(lines, i, inTable)).join("");
}

function cellContent(canvas: LeanCanvas, id: BlockId | null): string {
  if (!id) return `${pard("body", true)} \\cell `;
  const spec = BLOCK_SPECS[id];
  const block = canvas.blocks[id];
  let out = heading(block.heading || `${spec.number}. ${spec.label}`, true);
  const items = block.items.filter((item) => item.text.trim());
  out += items.length ? renderLines(items, true) : `${pard("body", true)} \\par `;
  const sub = (block.sub ?? []).filter((item) => item.text.trim());
  if (spec.subLabel && sub.length) {
    out += heading(block.subHeading || spec.subLabel, true);
    out += renderLines(sub, true);
  }
  return `${out}\\cell `;
}

/** Render an editable Lean Canvas back into a landscape RTF document. */
export function serializeLeanCanvasRtf(canvas: LeanCanvas): string {
  const { meta } = canvas;
  const fiveCols = [3080, 6160, 9240, 12320, 15400];
  const twoCols = [7700, 15400];

  const metaBits: string[] = [];
  if (meta.product) metaBits.push(`\\b Product:\\b0  ${esc(meta.product)}`);
  if (meta.date) metaBits.push(`\\b Date:\\b0  ${esc(meta.date)}`);
  if (meta.version) metaBits.push(`\\b Version:\\b0  ${esc(meta.version)}`);
  if (meta.owner) metaBits.push(`\\b Owner:\\b0  ${esc(meta.owner)}`);

  let doc = "{\\rtf1\\ansi\\ansicpg1252\\deff0\\uc1\n";
  doc += "{\\fonttbl{\\f0\\fswiss\\fcharset0 Calibri;}}\n";
  doc += styleSheet();
  doc += listTables();
  doc +=
    "\\paperw16838\\paperh11906\\landscape\\margl720\\margr720\\margt720\\margb720\\sectd\\lndscpsxn\\pgwsxn16838\\pghsxn11906\\f0\n";
  doc += heading(meta.title || "Lean Canvas", false, "title");
  if (meta.subtitle) doc += `${pard("subtitle", false)} ${esc(meta.subtitle)}\\par `;
  if (metaBits.length) doc += `${pard("meta", false)} ${metaBits.join("   ")}\\par `;

  // Row 1
  doc += rowPrefix(2600, fiveCols, ["start", undefined, "start", undefined, "start"]);
  doc += cellContent(canvas, "problem");
  doc += cellContent(canvas, "solution");
  doc += cellContent(canvas, "uvp");
  doc += cellContent(canvas, "unfairAdvantage");
  doc += cellContent(canvas, "customerSegments");
  doc += "\\row ";

  // Row 2
  doc += rowPrefix(2200, fiveCols, ["continue", undefined, "continue", undefined, "continue"]);
  doc += cellContent(canvas, null);
  doc += cellContent(canvas, "keyMetrics");
  doc += cellContent(canvas, null);
  doc += cellContent(canvas, "channels");
  doc += cellContent(canvas, null);
  doc += "\\row ";

  // Row 3
  doc += rowPrefix(1800, twoCols);
  doc += cellContent(canvas, "costStructure");
  doc += cellContent(canvas, "revenueStreams");
  doc += "\\row ";

  doc += `${pard("body", false)} \\par `;

  for (const section of canvas.sections) {
    const lines = section.lines.filter((item) => item.text.trim());
    if (!section.heading.trim() && !lines.length) continue;
    if (section.heading.trim()) doc += heading(section.heading, false, "sectionHeading");
    doc += renderLines(lines, false);
  }

  doc += "}";
  return doc;
}

export function canvasFileName(canvas: LeanCanvas): string {
  const base = (canvas.meta.product || canvas.meta.title || "lean-canvas")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 60);
  return `${base || "lean-canvas"}.rtf`;
}

import {
  BLOCK_SPECS,
  type BlockId,
  type LeanCanvas,
  type Line,
} from "../rtf/canvas";
import { type DocxPackage, clonePackage, writePackage, writePart } from "./package";
import { escapeXml } from "./xml";

/**
 * A bundled, house-styled Word document used as the base whenever a canvas has
 * no uploaded .docx to write back into (a blank start or an RTF import). It
 * carries the same named styles and list definitions the RTF writer uses, so a
 * clean Word export looks like the rest of the app's output rather than plain
 * Word defaults. Only `word/document.xml` and `word/numbering.xml` are written
 * at export time; the styles, content types and relationships live here.
 */

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/** Build the boilerplate parts of a valid, minimal .docx package. */
export function basePackage(): DocxPackage {
  const entries: Record<string, Uint8Array> = {};
  const enc = new TextEncoder();
  const add = (path: string, xml: string) => {
    entries[path] = enc.encode(xml);
  };

  add("[Content_Types].xml", CONTENT_TYPES);
  add("_rels/.rels", ROOT_RELS);
  add("word/_rels/document.xml.rels", DOCUMENT_RELS);
  add("word/styles.xml", STYLES);
  add("word/document.xml", "");
  add("word/numbering.xml", "");
  return { entries };
}

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
</Types>`;

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

const DOCUMENT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
</Relationships>`;

/**
 * Named paragraph styles mirroring the RTF stylesheet: Calibri throughout, with
 * the same sizes, bolding and spacing the RTF writer emits.
 */
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles ${NS}>
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
        <w:sz w:val="18"/><w:szCs w:val="18"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr><w:spacing w:after="20" w:line="240" w:lineRule="auto"/></w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:styleId="Normal" w:default="1">
    <w:name w:val="Normal"/><w:qFormat/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="CanvasTitle">
    <w:name w:val="Canvas Title"/><w:basedOn w:val="Normal"/><w:qFormat/>
    <w:pPr><w:spacing w:after="40"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="CanvasSubtitle">
    <w:name w:val="Canvas Subtitle"/><w:basedOn w:val="Normal"/><w:qFormat/>
    <w:pPr><w:spacing w:after="120"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="CanvasMeta">
    <w:name w:val="Canvas Meta"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:spacing w:after="160"/></w:pPr>
    <w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="CanvasBlockHeading">
    <w:name w:val="Canvas Block Heading"/><w:basedOn w:val="Normal"/><w:qFormat/>
    <w:pPr><w:spacing w:after="40"/></w:pPr>
    <w:rPr><w:b/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="CanvasSectionHeading">
    <w:name w:val="Canvas Section Heading"/><w:basedOn w:val="Normal"/><w:qFormat/>
    <w:pPr><w:spacing w:after="40"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="CanvasBody">
    <w:name w:val="Canvas Body"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:spacing w:after="20"/></w:pPr>
  </w:style>
</w:styles>`;

// ---------------------------------------------------------------------------
// Document body generation (clean — no tracked changes).
// ---------------------------------------------------------------------------

/** A run of text, optionally bold. Empty text emits nothing. */
function run(text: string, bold: boolean): string {
  if (!text) return "";
  const rPr = bold ? "<w:rPr><w:b/></w:rPr>" : "";
  return `<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`;
}

/** Split a line at its bold lead-in and emit its runs. */
function runs(text: string, boldLead: number): string {
  if (boldLead <= 0) return run(text, false);
  if (boldLead >= text.length) return run(text, true);
  return run(text.slice(0, boldLead), true) + run(text.slice(boldLead), false);
}

/** A paragraph using a named style. */
function styledPara(style: string, children: string): string {
  return `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${children}</w:p>`;
}

/** A list paragraph (real Word numbering) referencing a numId. */
function listPara(numId: string, children: string): string {
  return `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr><w:spacing w:after="20"/></w:pPr>${children}</w:p>`;
}

const BULLET_NUM_ID = "1";

/**
 * Allocate a fresh decimal numId per block/section that has numbered items, so
 * each numbered list restarts at 1 instead of continuing across the whole
 * document. Bullets share a single numId (a bullet is a bullet).
 */
function numberNumIds(canvas: LeanCanvas): {
  map: Map<string, string>;
  nums: string[];
} {
  const map = new Map<string, string>();
  let next = 2;
  const ensure = (key: string): string => {
    let id = map.get(key);
    if (!id) {
      id = String(next++);
      map.set(key, id);
    }
    return id;
  };
  const hasNumber = (lines: Line[]) => lines.some((l) => l.list === "number");
  for (const id of Object.keys(canvas.blocks) as BlockId[]) {
    const block = canvas.blocks[id];
    if (hasNumber(block.items) || (block.sub && hasNumber(block.sub))) ensure(id);
  }
  canvas.sections.forEach((section, i) => {
    if (hasNumber(section.lines)) ensure(`section:${i}`);
  });
  return { map, nums: [...map.values()] };
}

/** numbering.xml: one bullet abstractNum (shared) and one decimal abstractNum
 *  referenced by a fresh num per numbered list. */
function buildNumberingXml(nums: string[]): string {
  const decimalNums = nums
    .map(
      (id) =>
        `<w:num w:numId="${id}"><w:abstractNumId w:val="1"/>` +
        `<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>`,
    )
    .join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering ${NS}>
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="\u2022"/>
      <w:lvlJc w:val="left"/>
      <w:pPr><w:ind w:left="240" w:hanging="240"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>
      <w:lvlJc w:val="left"/>
      <w:pPr><w:ind w:left="240" w:hanging="240"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="${BULLET_NUM_ID}"><w:abstractNumId w:val="0"/></w:num>
  ${decimalNums}
</w:numbering>`;
}

function linePara(line: Line, numberId: string | undefined): string {
  const children = runs(line.text, line.boldLead ?? 0);
  if (line.list === "bullet") return listPara(BULLET_NUM_ID, children);
  if (line.list === "number" && numberId) return listPara(numberId, children);
  return styledPara("CanvasBody", children);
}

/** The paragraphs inside one block cell: heading, items, optional sub-box. */
function cellContent(canvas: LeanCanvas, id: BlockId, numberId: string | undefined): string {
  const spec = BLOCK_SPECS[id];
  const block = canvas.blocks[id];
  let out = styledPara(
    "CanvasBlockHeading",
    run(block.heading || `${spec.number}. ${spec.label}`, false),
  );
  const items = block.items.filter((l) => l.text.trim());
  out += items.length
    ? items.map((l) => linePara(l, numberId)).join("")
    : styledPara("CanvasBody", "");
  const sub = (block.sub ?? []).filter((l) => l.text.trim());
  if (spec.subLabel && sub.length) {
    out += styledPara("CanvasBlockHeading", run(block.subHeading || spec.subLabel, false));
    out += sub.map((l) => linePara(l, numberId)).join("");
  }
  return out;
}

function tc(width: number, gridSpan: number, vMerge: "restart" | "continue" | null, content: string): string {
  const span = gridSpan > 1 ? `<w:gridSpan w:val="${gridSpan}"/>` : "";
  const merge = vMerge ? `<w:vMerge${vMerge === "restart" ? ' w:val="restart"' : ""}/>` : "";
  return `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${span}${merge}</w:tcPr>${content}</w:tc>`;
}

const COL = 1540; // 10-column grid → 15400 twips content width
const HALF = COL * 5; // 7700 — the two bottom blocks span half the canvas each

function tableRow(height: number, cells: string[]): string {
  return `<w:tr><w:trPr><w:trHeight w:val="${height}" w:hRule="atLeast"/></w:trPr>${cells.join("")}</w:tr>`;
}

function table(canvas: LeanCanvas, nums: Map<string, string>): string {
  const idFor = (id: BlockId) => nums.get(id);
  const grid = `<w:tblGrid>${Array.from({ length: 10 }, () => `<w:gridCol w:w="${COL}"/>`).join("")}</w:tblGrid>`;
  const cellW = COL * 2;
  const empty = (vMerge: "continue") => tc(cellW, 2, vMerge, "<w:p/>");

  // Row 1: problem | solution | uvp | unfairAdvantage | customerSegments
  const row1 = tableRow(2600, [
    tc(cellW, 2, "restart", cellContent(canvas, "problem", idFor("problem"))),
    tc(cellW, 2, null, cellContent(canvas, "solution", idFor("solution"))),
    tc(cellW, 2, "restart", cellContent(canvas, "uvp", idFor("uvp"))),
    tc(cellW, 2, null, cellContent(canvas, "unfairAdvantage", idFor("unfairAdvantage"))),
    tc(cellW, 2, "restart", cellContent(canvas, "customerSegments", idFor("customerSegments"))),
  ]);
  // Row 2: (problem) | keyMetrics | (uvp) | channels | (customerSegments)
  const row2 = tableRow(2200, [
    empty("continue"),
    tc(cellW, 2, null, cellContent(canvas, "keyMetrics", idFor("keyMetrics"))),
    empty("continue"),
    tc(cellW, 2, null, cellContent(canvas, "channels", idFor("channels"))),
    empty("continue"),
  ]);
  // Row 3: costStructure (half) | revenueStreams (half)
  const row3 = tableRow(1800, [
    tc(HALF, 5, null, cellContent(canvas, "costStructure", idFor("costStructure"))),
    tc(HALF, 5, null, cellContent(canvas, "revenueStreams", idFor("revenueStreams"))),
  ]);

  return (
    `<w:tbl><w:tblPr><w:tblW w:w="${COL * 10}" w:type="dxa"/>` +
    `<w:tblBorders>` +
    `<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>` +
    `</w:tblBorders></w:tblPr>${grid}${row1}${row2}${row3}</w:tbl>`
  );
}

function metaParagraph(canvas: LeanCanvas): string {
  const { meta } = canvas;
  const bits: string[] = [];
  const bit = (label: string, value: string) =>
    `${run(`${label}: `, true)}${run(value, false)}`;
  if (meta.product) bits.push(bit("Product", meta.product));
  if (meta.date) bits.push(bit("Date", meta.date));
  if (meta.version) bits.push(bit("Version", meta.version));
  if (meta.owner) bits.push(bit("Owner", meta.owner));
  if (!bits.length) return "";
  return styledPara("CanvasMeta", bits.join(run("   ", false)));
}

function sections(canvas: LeanCanvas, nums: Map<string, string>): string {
  let out = styledPara("CanvasBody", "");
  canvas.sections.forEach((section, i) => {
    const lines = section.lines.filter((l) => l.text.trim());
    if (!section.heading.trim() && !lines.length) return;
    if (section.heading.trim()) {
      out += styledPara("CanvasSectionHeading", run(section.heading, false));
    }
    const numId = nums.get(`section:${i}`);
    out += lines.map((l) => linePara(l, numId)).join("");
  });
  return out;
}

/** Build document.xml and numbering.xml for a clean (untracked) Word export. */
export function buildParts(canvas: LeanCanvas): { document: string; numbering: string } {
  const { map: nums, nums: numIds } = numberNumIds(canvas);
  const numbering = buildNumberingXml(numIds);

  const body =
    styledPara("CanvasTitle", run(canvas.meta.title || "Lean Canvas", false)) +
    (canvas.meta.subtitle ? styledPara("CanvasSubtitle", run(canvas.meta.subtitle, false)) : "") +
    metaParagraph(canvas) +
    table(canvas, nums) +
    sections(canvas, nums);

  const document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document ${NS}><w:body>${body}<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr></w:body></w:document>`;

  return { document, numbering };
}

/**
 * Export any canvas as a clean Word document built on the bundled house-styled
 * base package. No baseline, no tracked changes — every paragraph is written
 * fresh. Used when the canvas did not come from a .docx upload.
 */
export function serializeCleanDocx(canvas: LeanCanvas): Uint8Array {
  const pkg = clonePackage(basePackage());
  const { document, numbering } = buildParts(canvas);
  writePart(pkg, "word/document.xml", document);
  writePart(pkg, "word/numbering.xml", numbering);
  return writePackage(pkg);
}

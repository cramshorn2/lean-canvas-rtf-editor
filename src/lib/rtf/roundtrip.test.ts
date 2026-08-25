import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

import { describe, expect, it } from "vitest";

import { BLOCK_IDS, type Line } from "./canvas";
import { parseLeanCanvasRtfWithReport } from "./parse";
import { serializeLeanCanvasRtf } from "./serialize";

const source = readFileSync(
  join(dirname(fileURLToPath(import.meta.url)), "__fixtures__/lean-canvas-example.rtf"),
  "utf8",
);

/** Marker plus text, i.e. how the line reads to a person. */
const render = (line: Line): string =>
  line.glyph ? `${line.glyph} ${line.text}` : line.text;

const EXPECTED_PROBLEM_LINES = [
  "1. Managers spend 4–6 hrs/week building rotas in spreadsheets.",
  "2. Last-minute sickness triggers a chain of phone calls and unfilled shifts.",
  "3. Rota errors cause payroll disputes and Working Time Regulations breaches.",
  "Excel/Google Sheets, WhatsApp groups, paper rotas pinned in the back office, enterprise workforce suites (Fourth, S4Labour).",
];

const suffixedHeadingSource = String.raw`{\rtf1\ansi\ansicpg1252\deff0\uc1
{\fonttbl{\f0\fswiss\fcharset0 Calibri;}}
\pard\sa40\b\fs32 Decision Canvas\b0\par
\pard\sa40\fs18 Intro subtitle\par
\pard\sa40\b\fs18 Section 1\b0\par
\pard\sa40\fs18 Provenance: copied from the source paper.\par
\pard\sa40\b\fs18 1. Problem [from source]\b0\par
\pard\sa20\fs18 1. Projects are planned around activities, not decisions.\par
\pard\sa20\fs18 2. Choices are recorded as outcomes, not as choices.\par
\pard\sa40\b\fs18 4. Solution [inferred]\b0\par
\pard\sa20\fs18 1. Map decisions before activities.\par
\pard\sa40\b\fs18 8. Key Metrics - draft\b0\par
\pard\sa20\fs18 \'95\tab Decision latency.\par
}`;

describe("lean canvas rtf import", () => {
  const { canvas, report } = parseLeanCanvasRtfWithReport(source);

  it("keeps list markers verbatim", () => {
    expect(canvas.blocks.problem.items[0]).toMatchObject({ list: "number", glyph: "1." });
    expect(canvas.blocks.keyMetrics.items[0]).toMatchObject({
      list: "bullet",
      glyph: "\u2022",
    });
  });

  it("imports every editable Problem-area line from the uploaded document", () => {
    const problemLines = [
      ...canvas.blocks.problem.items,
      ...(canvas.blocks.problem.sub ?? []),
    ];

    expect(problemLines).toHaveLength(4);
    expect(problemLines.map(render)).toEqual(EXPECTED_PROBLEM_LINES);
  });

  it("keeps trailing content as separate headed sections", () => {
    expect(canvas.sections.map((section) => section.heading)).toEqual([
      "Block-by-block detail",
      "How to use this canvas",
    ]);
    expect(canvas.sections[0]?.lines).toHaveLength(9);
    expect(canvas.sections[1]?.lines).toHaveLength(6);
  });

  it("places every paragraph somewhere editable", () => {
    const blockLines = BLOCK_IDS.reduce(
      (sum, id) => sum + canvas.blocks[id].items.length + (canvas.blocks[id].sub ?? []).length,
      0,
    );
    const sectionLines = canvas.sections.reduce(
      (sum, section) => sum + section.lines.length + (section.heading ? 1 : 0),
      0,
    );
    const headings = BLOCK_IDS.length + BLOCK_IDS.filter((id) => canvas.blocks[id].sub?.length).length;
    const meta = 3; // title, subtitle, two metadata paragraphs (product / date+version+owner)
    expect(report.unplaced).toEqual([]);
    expect(blockLines + sectionLines + headings + meta + 1).toBe(report.paragraphs);
  });



  it("maps suffixed block headings into canvas blocks instead of sections", () => {
    const { canvas, report } = parseLeanCanvasRtfWithReport(suffixedHeadingSource);

    expect(canvas.blocks.problem.items.map(render)).toEqual([
      "1. Projects are planned around activities, not decisions.",
      "2. Choices are recorded as outcomes, not as choices.",
    ]);
    expect(canvas.blocks.problem.heading).toBe("1. Problem [from source]");
    expect(canvas.blocks.solution.heading).toBe("4. Solution [inferred]");
    expect(canvas.blocks.solution.items.map(render)).toEqual([
      "1. Map decisions before activities.",
    ]);
    expect(canvas.blocks.keyMetrics.heading).toBe("8. Key Metrics - draft");
    expect(canvas.blocks.keyMetrics.items.map(render)).toEqual(["• Decision latency."]);
    expect(canvas.sections).toHaveLength(1);
    expect(canvas.sections[0]?.heading).toBe("Section 1");
    expect(canvas.sections[0]?.lines.map(render)).toEqual([
      "Provenance: copied from the source paper.",
    ]);
    expect(report.mappedHeadings.map((entry) => entry.heading)).toEqual([
      "1. Problem [from source]",
      "4. Solution [inferred]",
      "8. Key Metrics - draft",
    ]);
    expect(report.warnings).toEqual([]);
  });

  it("round-trips through serialize without changing content", () => {
    const again = parseLeanCanvasRtfWithReport(serializeLeanCanvasRtf(canvas)).canvas;
    expect(again.meta).toEqual(canvas.meta);
    for (const id of BLOCK_IDS) {
      expect(again.blocks[id].items).toEqual(canvas.blocks[id].items);
      expect(again.blocks[id].sub ?? []).toEqual(canvas.blocks[id].sub ?? []);
    }
    expect(
      [...again.blocks.problem.items, ...(again.blocks.problem.sub ?? [])].map(render),
    ).toEqual(EXPECTED_PROBLEM_LINES);
    expect(again.sections).toEqual(canvas.sections);
  });

  it("exports real RTF list structures, not just a list-named paragraph style", () => {
    const rtf = serializeLeanCanvasRtf(canvas);

    expect(rtf).toContain("{\\listtable");
    expect(rtf).toContain("{\\listoverridetable");
    expect(rtf).toContain("\\levelnfc23");
    expect(rtf).toContain("\\levelnfc0");
    expect(rtf).toContain("\\ls1\\ilvl0");
    expect(rtf).toContain("\\ls2\\ilvl0");
    expect(rtf).toContain("{\\listtext");
  });

  it("round-trips mapped source qualifiers in block headings", () => {
    const { canvas } = parseLeanCanvasRtfWithReport(suffixedHeadingSource);
    const again = parseLeanCanvasRtfWithReport(serializeLeanCanvasRtf(canvas)).canvas;

    expect(again.blocks.problem.heading).toBe("1. Problem [from source]");
    expect(again.blocks.solution.heading).toBe("4. Solution [inferred]");
    expect(again.blocks.keyMetrics.heading).toBe("8. Key Metrics - draft");
    expect(again.blocks.problem.items).toEqual(canvas.blocks.problem.items);
    expect(again.blocks.solution.items).toEqual(canvas.blocks.solution.items);
    expect(again.blocks.keyMetrics.items).toEqual(canvas.blocks.keyMetrics.items);
  });
});

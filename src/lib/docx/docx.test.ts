import { readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";

import { parseDocx, readBodyParagraphs } from "./read";
import { readNumbering } from "./numbering";
import { readPackage, readPart } from "./package";
import { serializeDocx, summarizeChanges } from "./write";
import { descendants, parseXml, textOf } from "./xml";
import type { LeanCanvas, Line } from "../rtf/canvas";

const FIXTURE = join(__dirname, "__fixtures__", "decision-navigator-lean-canvas.docx");
const bytes = () => new Uint8Array(readFileSync(FIXTURE));

function firstBlockLines(canvas: LeanCanvas): Line[] {
  return canvas.blocks.problem.items;
}

describe("docx import", () => {
  it("maps the canvas table into blocks without losing lines", () => {
    const { canvas, report } = parseDocx(bytes());
    const filled = report.blocks.filter((block) => block.items + block.sub > 0);
    expect(filled.length).toBeGreaterThanOrEqual(9);
    expect(report.unplaced).toEqual([]);
    expect(firstBlockLines(canvas).length).toBeGreaterThan(0);
  });

  it("keeps line text verbatim, with list markers held as structure", () => {
    const { canvas } = parseDocx(bytes());
    for (const line of firstBlockLines(canvas)) {
      // No literal "1." or bullet glyph is baked into the text.
      expect(line.text).not.toMatch(/^\s*(?:[\u2022\u25cf-]|\d+[.)])\s/);
      expect(line.text.trim()).not.toBe("");
    }
  });

  it("resolves Word numbering into bullet and numbered list kinds", () => {
    const pkg = readPackage(bytes());
    const numbering = readNumbering(pkg);
    const kinds = new Set(
      readBodyParagraphs(pkg, numbering)
        .filter((p) => p.text.trim())
        .map((p) => p.list),
    );
    expect(kinds.has("bullet") || kinds.has("number")).toBe(true);
  });

  it("records provenance so every imported line can be edited in place", () => {
    const { canvas } = parseDocx(bytes());
    for (const line of firstBlockLines(canvas)) {
      expect(typeof line.src).toBe("number");
    }
  });
});

describe("docx export", () => {
  it("round-trips an untouched canvas with no revisions", () => {
    const source = parseDocx(bytes());
    const out = serializeDocx({
      pkg: source.pkg,
      numbering: source.numbering,
      baseline: source.canvas,
      canvas: source.canvas,
      options: { author: "Tester", date: "2026-01-01T00:00:00Z", track: true },
    });
    const xml = readPart(readPackage(out), "word/document.xml") ?? "";
    expect(xml).not.toContain('w:author="Tester"');

    const again = parseDocx(out);
    expect(again.canvas.blocks.problem.items.map((l) => l.text)).toEqual(
      source.canvas.blocks.problem.items.map((l) => l.text),
    );
  });

  it("writes an edited line as a tracked deletion plus insertion", () => {
    const source = parseDocx(bytes());
    const edited = structuredClone(source.canvas);
    const first = edited.blocks.problem.items[0];
    if (!first) throw new Error("fixture has no Problem lines");
    first.text = `${first.text} (revised)`;

    const out = serializeDocx({
      pkg: source.pkg,
      numbering: source.numbering,
      baseline: source.canvas,
      canvas: edited,
      options: { author: "Tester", date: "2026-01-01T00:00:00Z", track: true },
    });
    const xml = readPart(readPackage(out), "word/document.xml") ?? "";
    expect(xml).toContain('w:author="Tester"');

    const root = parseXml(xml);
    const inserted = descendants(root, "w:ins").map((node) => textOf(node));
    expect(inserted.join("")).toContain("(revised)");

    // Re-importing shows the accepted text, since deletions are ignored on read.
    const again = parseDocx(out);
    expect(again.canvas.blocks.problem.items[0]?.text).toBe(first.text);
  });

  it("writes a new line as a tracked insertion", () => {
    const source = parseDocx(bytes());
    const edited = structuredClone(source.canvas);
    const template = edited.blocks.problem.items[0];
    if (!template) throw new Error("fixture has no Problem lines");
    edited.blocks.problem.items.push({ text: "Brand new problem", list: template.list });

    expect(summarizeChanges(source.canvas, edited)).toMatchObject({ added: 1, modified: 0 });

    const out = serializeDocx({
      pkg: source.pkg,
      numbering: source.numbering,
      baseline: source.canvas,
      canvas: edited,
      options: { author: "Tester", date: "2026-01-01T00:00:00Z", track: true },
    });
    const again = parseDocx(out);
    expect(again.canvas.blocks.problem.items.map((l) => l.text)).toContain("Brand new problem");
    const xml = readPart(readPackage(out), "word/document.xml") ?? "";
    expect(descendants(parseXml(xml), "w:ins").map(textOf).join("")).toContain(
      "Brand new problem",
    );
  });

  it("writes a removed line as a tracked deletion and drops it on re-import", () => {
    const source = parseDocx(bytes());
    const edited = structuredClone(source.canvas);
    const target = edited.blocks.problem.items[0];
    if (!target) throw new Error("fixture has no Problem lines");
    const removedText = target.text;
    target.text = "";

    expect(summarizeChanges(source.canvas, edited).removed).toBe(1);

    const out = serializeDocx({
      pkg: source.pkg,
      numbering: source.numbering,
      baseline: source.canvas,
      canvas: edited,
      options: { author: "Tester", date: "2026-01-01T00:00:00Z", track: true },
    });
    const again = parseDocx(out);
    expect(again.canvas.blocks.problem.items.map((l) => l.text)).not.toContain(removedText);
    const xml = readPart(readPackage(out), "word/document.xml") ?? "";
    expect(descendants(parseXml(xml), "w:del").map(textOf).join("")).toContain(removedText);
  });

  it("tracks edits to headings and the title, not just block content", () => {
    const source = parseDocx(bytes());
    const edited = structuredClone(source.canvas);
    edited.meta.title = `${edited.meta.title} v2`;
    edited.blocks.problem.heading = "1. Problem [reviewed]";

    const out = serializeDocx({
      pkg: source.pkg,
      numbering: source.numbering,
      baseline: source.canvas,
      canvas: edited,
      options: { author: "Tester", date: "2026-01-01T00:00:00Z", track: true },
    });
    const xml = readPart(readPackage(out), "word/document.xml") ?? "";
    const inserted = descendants(parseXml(xml), "w:ins").map(textOf).join("|");
    expect(inserted).toContain("v2");
    expect(inserted).toContain("reviewed");

    const again = parseDocx(out);
    expect(again.canvas.meta.title).toBe(edited.meta.title);
    expect(again.canvas.blocks.problem.heading).toBe("1. Problem [reviewed]");
    // The renamed heading still maps to the same block, so content is intact.
    expect(again.canvas.blocks.problem.items).toHaveLength(
      source.canvas.blocks.problem.items.length,
    );
  });

  it("applies edits directly when change tracking is off", () => {
    const source = parseDocx(bytes());
    const edited = structuredClone(source.canvas);
    const first = edited.blocks.problem.items[0];
    if (!first) throw new Error("fixture has no Problem lines");
    first.text = "Straight replacement";

    const out = serializeDocx({
      pkg: source.pkg,
      numbering: source.numbering,
      baseline: source.canvas,
      canvas: edited,
      options: { author: "Tester", date: "2026-01-01T00:00:00Z", track: false },
    });
    const xml = readPart(readPackage(out), "word/document.xml") ?? "";
    expect(xml).not.toContain("<w:ins ");
    expect(parseDocx(out).canvas.blocks.problem.items[0]?.text).toBe("Straight replacement");
  });

  it("preserves every other part of the package byte-for-byte", () => {
    const source = parseDocx(bytes());
    const out = serializeDocx({
      pkg: source.pkg,
      numbering: source.numbering,
      baseline: source.canvas,
      canvas: source.canvas,
      options: { author: "Tester", date: "2026-01-01T00:00:00Z", track: true },
    });
    const before = readPackage(bytes()).entries;
    const after = readPackage(out).entries;
    expect(Object.keys(after).sort()).toEqual(Object.keys(before).sort());
    for (const name of Object.keys(before)) {
      if (name === "word/document.xml") continue;
      expect(Buffer.from(after[name]!).equals(Buffer.from(before[name]!))).toBe(true);
    }
  });
});

import { describe, expect, it } from "vitest";

import { diffText, hasChanges } from "./diff";

const render = (before: string, after: string) =>
  diffText(before, after)
    .map((segment) =>
      segment.kind === "equal"
        ? segment.text
        : `${segment.kind === "insert" ? "+" : "-"}[${segment.text}]`,
    )
    .join("");

describe("diffText", () => {
  it("reports no changes for identical text", () => {
    expect(hasChanges(diffText("Same line", "Same line"))).toBe(false);
  });

  it("marks a single changed word, not the whole line", () => {
    expect(render("Founders lose weeks", "Founders lose months")).toBe(
      "Founders lose -[week]+[month]s",
    );
  });

  it("marks an insertion inside a sentence", () => {
    expect(render("Decision quality", "Decision quality matters")).toBe(
      "Decision quality+[ matters]",
    );
  });

  it("marks a deletion inside a sentence", () => {
    expect(render("No shared decision record", "No decision record")).toBe(
      "No -[shared ]decision record",
    );
  });

  it("keeps deletions before insertions", () => {
    const kinds = diffText("alpha", "beta").map((segment) => segment.kind);
    expect(kinds.indexOf("delete")).toBeLessThan(kinds.indexOf("insert"));
  });

  it("reconstructs both sides from the segments", () => {
    const before = "Teams stall on ambiguous, high-stakes calls.";
    const after = "Teams stall on ambiguous, high-stakes decisions every week.";
    const segments = diffText(before, after);
    const rebuiltBefore = segments
      .filter((s) => s.kind !== "insert")
      .map((s) => s.text)
      .join("");
    const rebuiltAfter = segments
      .filter((s) => s.kind !== "delete")
      .map((s) => s.text)
      .join("");
    expect(rebuiltBefore).toBe(before);
    expect(rebuiltAfter).toBe(after);
  });
});

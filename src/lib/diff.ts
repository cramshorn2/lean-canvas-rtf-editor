/**
 * Character-level text diff used for change tracking, both on screen and when
 * writing Word revisions.
 *
 * The algorithm is a plain longest-common-subsequence over characters. Canvas
 * lines are short (a sentence or a bullet), so the quadratic table is cheap,
 * and common prefixes and suffixes are stripped first which makes typical
 * single-word edits nearly free.
 */

export type DiffKind = "equal" | "insert" | "delete";

export type DiffSegment = {
  kind: DiffKind;
  /** The text of this segment: from `before` for deletions, `after` otherwise. */
  text: string;
};

/** Guard against pathological inputs; beyond this we fall back to prefix/suffix. */
const MAX_CELLS = 1_000_000;

/** Equal runs shorter than this between two edits read as noise, so they are
 * absorbed into the surrounding change instead of fragmenting it. */
const MIN_EQUAL_RUN = 3;

function push(out: DiffSegment[], kind: DiffKind, text: string): void {
  if (!text) return;
  const last = out[out.length - 1];
  if (last && last.kind === kind) last.text += text;
  else out.push({ kind, text });
}

function lcsSegments(before: string, after: string): DiffSegment[] {
  const n = before.length;
  const m = after.length;
  const width = m + 1;
  // table[i * width + j] = LCS length of before[i..] and after[j..]
  const table = new Uint32Array((n + 1) * width);
  for (let i = n - 1; i >= 0; i -= 1) {
    for (let j = m - 1; j >= 0; j -= 1) {
      table[i * width + j] =
        before[i] === after[j]
          ? table[(i + 1) * width + j + 1]! + 1
          : Math.max(table[(i + 1) * width + j]!, table[i * width + j + 1]!);
    }
  }

  const out: DiffSegment[] = [];
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    if (before[i] === after[j]) {
      push(out, "equal", after[j]!);
      i += 1;
      j += 1;
    } else if (table[(i + 1) * width + j]! >= table[i * width + j + 1]!) {
      push(out, "delete", before[i]!);
      i += 1;
    } else {
      push(out, "insert", after[j]!);
      j += 1;
    }
  }
  push(out, "delete", before.slice(i));
  push(out, "insert", after.slice(j));
  return out;
}

/** Absorb very short equal runs that sit between two changes. */
function coalesce(segments: DiffSegment[]): DiffSegment[] {
  const out: DiffSegment[] = [];
  for (let index = 0; index < segments.length; index += 1) {
    const segment = segments[index]!;
    const isInnerEqual =
      segment.kind === "equal" &&
      index > 0 &&
      index < segments.length - 1 &&
      segment.text.length < MIN_EQUAL_RUN &&
      segment.text.trim() !== "";
    if (!isInnerEqual) {
      push(out, segment.kind, segment.text);
      continue;
    }
    push(out, "delete", segment.text);
    push(out, "insert", segment.text);
  }
  // Normalise ordering so every change reads as deletion followed by insertion.
  const ordered: DiffSegment[] = [];
  for (let index = 0; index < out.length; index += 1) {
    const segment = out[index]!;
    const next = out[index + 1];
    if (segment.kind === "insert" && next?.kind === "delete") {
      ordered.push(next, segment);
      index += 1;
      continue;
    }
    ordered.push(segment);
  }
  return ordered;
}

/**
 * Diff two strings at character granularity, returning them as a run of equal,
 * deleted and inserted segments in reading order.
 */
export function diffText(before: string, after: string): DiffSegment[] {
  if (before === after) return before ? [{ kind: "equal", text: before }] : [];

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

  const prefix = after.slice(0, head);
  const suffix = after.slice(after.length - tail);
  const middleBefore = before.slice(head, before.length - tail);
  const middleAfter = after.slice(head, after.length - tail);

  const segments: DiffSegment[] = [];
  push(segments, "equal", prefix);
  if ((middleBefore.length + 1) * (middleAfter.length + 1) > MAX_CELLS) {
    push(segments, "delete", middleBefore);
    push(segments, "insert", middleAfter);
  } else {
    for (const segment of coalesce(lcsSegments(middleBefore, middleAfter))) {
      push(segments, segment.kind, segment.text);
    }
  }
  push(segments, "equal", suffix);
  return segments;
}

/** True when the two strings differ. */
export function hasChanges(segments: DiffSegment[]): boolean {
  return segments.some((segment) => segment.kind !== "equal");
}

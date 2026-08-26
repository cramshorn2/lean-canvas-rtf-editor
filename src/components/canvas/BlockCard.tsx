import type { CSSProperties, KeyboardEvent } from "react";
import { useEffect, useRef, useState } from "react";

import { diffText } from "@/lib/diff";
import { type Line, lineGutter } from "@/lib/rtf/canvas";

import { cn } from "@/lib/utils";

/**
 * Original text of every imported line, keyed by its source paragraph. Used to
 * show what changed on screen; empty when the canvas was started blank (there
 * is no baseline to compare against).
 */
export type Baseline = Map<number, string>;

export function AutoTextarea({
  value,
  onChange,
  placeholder,
  className,
  ariaLabel,
  minRows = 3,
  style,
  textareaRef,
  onKeyDown,
  onFocus,
  onBlur,
}: {
  value: string;
  onChange: (value: string) => void;
  placeholder?: string | undefined;
  className?: string | undefined;
  ariaLabel: string;
  minRows?: number | undefined;
  style?: CSSProperties | undefined;
  textareaRef?: ((el: HTMLTextAreaElement | null) => void) | undefined;
  onKeyDown?: ((event: KeyboardEvent<HTMLTextAreaElement>) => void) | undefined;
  onFocus?: (() => void) | undefined;
  onBlur?: (() => void) | undefined;
}) {
  const ref = useRef<HTMLTextAreaElement | null>(null);

  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    const resize = () => {
      el.style.height = "auto";
      el.style.height = `${Math.ceil(el.scrollHeight) + 2}px`;
    };
    resize();
    const observer = new ResizeObserver(resize);
    observer.observe(el);
    window.addEventListener("resize", resize);
    return () => {
      observer.disconnect();
      window.removeEventListener("resize", resize);
    };
  }, [value]);

  return (
    <textarea
      ref={(el) => {
        ref.current = el;
        textareaRef?.(el);
      }}
      aria-label={ariaLabel}
      rows={minRows}
      style={style}
      value={value}
      placeholder={placeholder}
      onKeyDown={onKeyDown}
      onFocus={onFocus}
      onBlur={onBlur}
      onChange={(event) => onChange(event.target.value)}
      className={cn(
        "w-full resize-none overflow-hidden bg-transparent text-sm leading-relaxed text-foreground outline-none",
        "placeholder:text-muted-foreground/70 focus:ring-0",
        className,
      )}
    />
  );
}


type LineStatus = "unchanged" | "added" | "modified" | "removed";

function statusOf(line: Line, baseline: Baseline | undefined): LineStatus {
  if (line.src === undefined) return line.text.trim() ? "added" : "unchanged";
  const before = baseline?.get(line.src);
  if (before === undefined) return "unchanged";
  if (!line.text.trim()) return "removed";
  return line.text === before ? "unchanged" : "modified";
}

/**
 * Renders structured lines. Lines that carry list formatting are shown as a real
 * list — marker in a hanging gutter, body text editable — matching how they are
 * written back out. Enter starts a sibling item of the same kind; Backspace at
 * the start of an item merges it into the one above.
 *
 * When a baseline is supplied, edits are marked up on screen the same way Word
 * will show them: insertions underlined, deletions struck through, and the
 * original wording kept visible next to a changed line.
 */
export function LineEditor({
  lines,
  onChange,
  placeholder,
  ariaLabel,
  minRows = 3,
  className,
  baseline,
  showChanges = false,
}: {
  lines: Line[];
  onChange: (lines: Line[]) => void;
  placeholder?: string | undefined;
  ariaLabel: string;
  minRows?: number | undefined;
  className?: string | undefined;
  baseline?: Baseline | undefined;
  showChanges?: boolean | undefined;
}) {
  const isList = lines.some((line) => line.list !== "none");
  /** An imported baseline exists: change indicators (left border) are shown. */
  const hasBaseline = Boolean(baseline && baseline.size);
  /** Inline markup (strikethroughs/underlines) is shown only when toggled on. */
  const tracking = Boolean(showChanges && hasBaseline);
  const refs = useRef(new Map<number, HTMLTextAreaElement>());
  const [editing, setEditing] = useState<number | null>(null);
  const [focusTarget, setFocusTarget] = useState<{ index: number; cursor: number | "end" } | null>(
    null,
  );



  useEffect(() => {
    if (focusTarget === null) return;
    const el = refs.current.get(focusTarget.index);
    if (el) {
      el.focus();
      const cursor =
        focusTarget.cursor === "end"
          ? el.value.length
          : Math.min(focusTarget.cursor, el.value.length);
      el.setSelectionRange(cursor, cursor);
    }
    setFocusTarget(null);
  }, [focusTarget, lines]);

  const setText = (index: number, text: string) => {
    const next = [...lines];
    const line = next[index];
    if (!line) return;
    next[index] = { ...line, text };
    onChange(next);
  };

  /**
   * Removing a line that came from the source keeps it in place with empty text
   * so the deletion can still be shown on screen and exported as a Word
   * revision. Lines the user added are simply dropped.
   */
  const removeLine = (index: number) => {
    const line = lines[index];
    if (!line) return;
    if (line.src !== undefined && baseline?.has(line.src)) {
      setText(index, "");
      setFocusTarget({ index: Math.max(0, index - 1), cursor: "end" });
      return;
    }
    if (lines.length <= 1) {
      setText(index, "");
      return;
    }
    const next = [...lines];
    next.splice(index, 1);
    onChange(next);
    setFocusTarget({ index: Math.max(0, index - 1), cursor: "end" });
  };

  const mergeWithPrevious = (index: number) => {
    const previous = lines[index - 1];
    const current = lines[index];
    if (!previous || !current) return;
    const next = [...lines];
    next[index - 1] = { ...previous, text: `${previous.text}${current.text}` };
    // The merged-away line keeps its provenance as an emptied source line.
    if (current.src !== undefined && baseline?.has(current.src)) {
      next[index] = { ...current, text: "" };
    } else {
      next.splice(index, 1);
    }
    onChange(next);
    setFocusTarget({ index: index - 1, cursor: previous.text.length });
  };

  const mergeWithNext = (index: number) => {
    const current = lines[index];
    const following = lines[index + 1];
    if (!current || !following) return;
    const next = [...lines];
    next[index] = { ...current, text: `${current.text}${following.text}` };
    if (following.src !== undefined && baseline?.has(following.src)) {
      next[index + 1] = { ...following, text: "" };
    } else {
      next.splice(index + 1, 1);
    }
    onChange(next);
    setFocusTarget({ index, cursor: current.text.length });
  };

  /** Enter splits the current item and creates a sibling of the same list kind. */
  const handleEnter = (index: number, event: KeyboardEvent<HTMLTextAreaElement>) => {
    if (event.key !== "Enter" || event.shiftKey) return;
    event.preventDefault();
    const el = event.currentTarget;
    const caret = el.selectionStart ?? el.value.length;
    const before = el.value.slice(0, caret);
    const after = el.value.slice(caret);
    const current = lines[index];
    if (!current) return;

    // Inherit list formatting from this line, or the nearest formatted line above.
    let inherited: Line["list"] = current.list;
    let glyph = current.glyph;
    if (inherited === "none") {
      for (let i = index - 1; i >= 0; i -= 1) {
        const above = lines[i];
        if (above && above.list !== "none") {
          inherited = above.list;
          glyph = above.glyph;
          break;
        }
      }
    }

    const next = [...lines];
    next.splice(
      index,
      1,
      { ...current, text: before },
      // A new line has no `src`: it will be exported as a tracked insertion.
      { text: after, list: inherited, glyph: inherited === "bullet" ? glyph : undefined },
    );
    onChange(next);
    setFocusTarget({ index: index + 1, cursor: 0 });
  };

  const handleKeyDown = (index: number, event: KeyboardEvent<HTMLTextAreaElement>) => {
    handleEnter(index, event);
    if (event.defaultPrevented || event.altKey || event.ctrlKey || event.metaKey) return;

    const el = event.currentTarget;
    const start = el.selectionStart ?? 0;
    const end = el.selectionEnd ?? start;
    if (start !== end) return;

    if (event.key === "Backspace" && start === 0) {
      event.preventDefault();
      if (el.value.length === 0) removeLine(index);
      else if (index > 0) mergeWithPrevious(index);
      return;
    }

    if (event.key === "Delete" && start === el.value.length) {
      event.preventDefault();
      if (el.value.length === 0 && index === lines.length - 1) removeLine(index);
      else mergeWithNext(index);
    }
  };

  if (!isList && !hasBaseline) {
    // No list formatting and nothing to mark up: one textarea over the whole
    // block reads best.
    const asText = lines.map((line) => line.text).join("\n");
    return (
      <div className={className}>
        <AutoTextarea
          ariaLabel={ariaLabel}
          minRows={minRows}
          value={asText}
          placeholder={placeholder}
          onChange={(value) => {
            const parts = value.split("\n");
            onChange(
              parts.map((text, index) => {
                const existing = lines[index];
                return existing ? { ...existing, text } : { text, list: "none" as const };
              }),
            );
          }}
        />
      </div>
    );
  }

  return (
    <ul className={cn("flex flex-col gap-1", className)}>
      {lines.map((line, index) => {
        const glyph = isList ? lineGutter(lines, index) : null;
        const status = hasBaseline ? statusOf(line, baseline) : "unchanged";
        const before = line.src !== undefined ? baseline?.get(line.src) : undefined;
        // A changed line is shown as Word-style markup in place until it is
        // focused, at which point it becomes the plain editable text box.
        const reviewing =
          tracking &&
          editing !== index &&
          before !== undefined &&
          (status === "modified" || status === "removed");
        return (
          <li
            key={index}
            className={cn(
              "flex items-start gap-2",
              status !== "unchanged" && "-ml-2 border-l-2 pl-2",
              status === "added" && "border-l-change-insert",
              status === "modified" && "border-l-change-modify",
              status === "removed" && "border-l-change-delete",
            )}
          >
            {glyph ? (
              <span
                aria-hidden
                className="min-w-[1.1rem] shrink-0 select-none pt-px text-sm leading-relaxed tabular-nums text-muted-foreground"
              >
                {glyph}
              </span>
            ) : null}
            <div className="flex-1">
              {reviewing ? (
                <p
                  role="button"
                  tabIndex={0}
                  aria-label={`${ariaLabel} line ${index + 1} — tracked change, click to edit`}
                  title={
                    status === "removed"
                      ? "Deleted — will be exported as a tracked deletion"
                      : "Edited — click to change the text again"
                  }
                  className="cursor-text text-sm leading-relaxed outline-none focus-visible:ring-1 focus-visible:ring-ring"
                  onClick={() => {
                    setEditing(index);
                    setFocusTarget({ index, cursor: "end" });
                  }}
                  onFocus={() => {
                    setEditing(index);
                    setFocusTarget({ index, cursor: "end" });
                  }}
                >
                  {status === "removed" ? (
                    <span className="text-change-delete line-through">{before}</span>
                  ) : (
                    <DiffMarkup before={before} after={line.text} />
                  )}
                </p>
              ) : (
                <AutoTextarea
                  ariaLabel={`${ariaLabel} line ${index + 1}`}
                  minRows={1}
                  value={line.text}
                  placeholder={index === 0 ? placeholder : undefined}
                  textareaRef={(el) => {
                    if (el) refs.current.set(index, el);
                    else refs.current.delete(index);
                  }}
                  onKeyDown={(event) => handleKeyDown(index, event)}
                  onFocus={() => setEditing(index)}
                  onBlur={() => setEditing((current) => (current === index ? null : current))}
                  onChange={(value) => setText(index, value.replace(/\n/g, " "))}
                  className={cn(
                    tracking &&
                      status === "added" &&
                      "text-change-insert underline decoration-change-insert decoration-1 underline-offset-2",
                  )}
                />
              )}
            </div>
          </li>
        );
      })}
    </ul>
  );
}

/**
 * Character-level markup of one line: unchanged stretches plain, removed
 * characters struck through and added characters underlined — the same
 * granularity the Word export writes as revisions.
 */
export function DiffMarkup({ before, after }: { before: string; after: string }) {
  const segments = diffText(before, after);
  return (
    <>
      {segments.map((segment, index) => (
        <span
          key={index}
          className={cn(
            segment.kind === "delete" && "text-change-delete line-through",
            segment.kind === "insert" &&
              "text-change-insert underline decoration-change-insert decoration-1 underline-offset-2",
          )}
        >
          {segment.text}
        </span>
      ))}
    </>
  );
}





export function BlockCard({
  heading,
  onHeadingChange,
  items,
  onItemsChange,
  placeholder,
  subHeading,
  onSubHeadingChange,
  subItems,
  onSubItemsChange,
  subPlaceholder,
  className,
  baseline,
  showChanges,
}: {
  heading: string;
  onHeadingChange: (heading: string) => void;
  items: Line[];
  onItemsChange: (items: Line[]) => void;
  placeholder?: string | undefined;
  subHeading?: string | undefined;
  onSubHeadingChange?: ((heading: string) => void) | undefined;
  subItems?: Line[] | undefined;
  onSubItemsChange?: ((items: Line[]) => void) | undefined;
  subPlaceholder?: string | undefined;
  className?: string | undefined;
  baseline?: Baseline | undefined;
  showChanges?: boolean | undefined;
}) {
  return (
    <section
      className={cn(
        "flex flex-col gap-3 border border-border bg-card p-4 shadow-[0_1px_0_0_rgba(0,0,0,0.03)]",
        "transition-colors focus-within:border-primary/60",
        className,
      )}
    >
      <header>
        <AutoTextarea
          ariaLabel="Block heading"
          minRows={1}
          value={heading}
          onChange={onHeadingChange}
          className="text-sm font-semibold leading-snug tracking-tight"
        />
      </header>

      <LineEditor
        ariaLabel={heading || "Block content"}
        lines={items}
        placeholder={placeholder}
        onChange={onItemsChange}
        baseline={baseline}
        showChanges={showChanges}
      />

      {subHeading !== undefined && onSubItemsChange ? (
        <div className="border-t border-dashed border-border pt-3">
          <AutoTextarea
            ariaLabel="Sub-block heading"
            minRows={1}
            value={subHeading}
            onChange={(value) => onSubHeadingChange?.(value)}
            className="mb-1 text-[0.7rem] font-semibold uppercase leading-snug tracking-[0.08em] text-muted-foreground"
          />
          <LineEditor
            ariaLabel={subHeading || "Sub-block content"}
            minRows={2}
            lines={subItems ?? []}
            placeholder={subPlaceholder}
            onChange={onSubItemsChange}
            baseline={baseline}
            showChanges={showChanges}
          />
        </div>
      ) : null}
    </section>
  );
}

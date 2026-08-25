import type { CSSProperties, KeyboardEvent } from "react";
import { useEffect, useRef, useState } from "react";

import { detectMarker } from "@/lib/rtf/canvas";
import { cn } from "@/lib/utils";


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
      onChange={(event) => onChange(event.target.value)}
      className={cn(
        "w-full resize-none overflow-hidden bg-transparent text-sm leading-relaxed text-foreground outline-none",
        "placeholder:text-muted-foreground/70 focus:ring-0",
        className,
      )}
    />
  );
}

/** "1." -> "." , "2)" -> ")" */
function numberSuffix(label: string): string {
  return label.replace(/^\d+/, "") || ".";
}

/** Re-number every numbered line in order, keeping its punctuation style. */
function renumber(lines: string[]): string[] {
  let n = 0;
  return lines.map((line) => {
    const marker = detectMarker(line);
    if (marker.kind !== "number") return line;
    n += 1;
    return `${n}${numberSuffix(marker.label)} ${marker.body}`;
  });
}

/**
 * Renders stored (verbatim) lines. When any line carries a bullet or number
 * marker, the lines are shown as a real list — marker in a hanging gutter,
 * body text editable — mirroring how they are written back to RTF. Pressing
 * Enter starts a new list item with the matching marker. Otherwise a single
 * paragraph textarea is used.
 */
export function LineEditor({
  lines,
  onChange,
  placeholder,
  ariaLabel,
  minRows = 3,
  className,
}: {
  lines: string[];
  onChange: (lines: string[]) => void;
  placeholder?: string | undefined;
  ariaLabel: string;
  minRows?: number | undefined;
  className?: string | undefined;
}) {
  const markers = lines.map((line) => detectMarker(line));
  const isList = markers.some((marker) => marker.kind !== "plain");
  const refs = useRef(new Map<number, HTMLTextAreaElement>());
  const [focusTarget, setFocusTarget] = useState<{ index: number; cursor: number | "end" } | null>(null);

  useEffect(() => {
    if (focusTarget === null) return;
    const el = refs.current.get(focusTarget.index);
    if (el) {
      el.focus();
      const cursor = focusTarget.cursor === "end"
        ? el.value.length
        : Math.min(focusTarget.cursor, el.value.length);
      el.setSelectionRange(cursor, cursor);
    }
    setFocusTarget(null);
  }, [focusTarget, lines]);

  if (!isList) {
    return (
      <AutoTextarea
        ariaLabel={ariaLabel}
        minRows={minRows}
        className={className}
        value={lines.join("\n")}
        placeholder={placeholder}
        onChange={(value) => onChange(value.split("\n"))}
      />
    );
  }

  const markerOf = (index: number): string => {
    const marker = markers[index];
    if (marker?.kind === "bullet") return marker.glyph;
    if (marker?.kind === "number") return marker.label;
    return "";
  };

  const setLine = (index: number, body: string) => {
    const next = [...lines];
    const glyph = markerOf(index);
    next[index] = glyph ? `${glyph} ${body}` : body;
    onChange(next);
  };

  const bodyOf = (index: number): string => {
    const marker = markers[index];
    if (marker?.kind === "bullet" || marker?.kind === "number") return marker.body;
    return lines[index] ?? "";
  };

  const composeLine = (index: number, body: string): string => {
    const glyph = markerOf(index);
    return glyph ? `${glyph} ${body}` : body;
  };

  const removeLine = (index: number) => {
    if (lines.length <= 1) return;
    const next = [...lines];
    next.splice(index, 1);
    onChange(renumber(next));
    setFocusTarget({ index: Math.max(0, index - 1), cursor: "end" });
  };

  const mergeWithPrevious = (index: number) => {
    if (index <= 0) return;
    const previousBody = bodyOf(index - 1);
    const currentBody = bodyOf(index);
    const next = [...lines];
    next.splice(index - 1, 2, composeLine(index - 1, `${previousBody}${currentBody}`));
    onChange(renumber(next));
    setFocusTarget({ index: index - 1, cursor: previousBody.length });
  };

  const mergeWithNext = (index: number) => {
    if (index >= lines.length - 1) return;
    const currentBody = bodyOf(index);
    const nextBody = bodyOf(index + 1);
    const next = [...lines];
    next.splice(index, 2, composeLine(index, `${currentBody}${nextBody}`));
    onChange(renumber(next));
    setFocusTarget({ index, cursor: currentBody.length });
  };

  /** Enter splits the current item and creates a sibling with the same marker. */
  const handleEnter = (index: number, event: KeyboardEvent<HTMLTextAreaElement>) => {
    if (event.key !== "Enter" || event.shiftKey) return;
    event.preventDefault();
    const el = event.currentTarget;
    const caret = el.selectionStart ?? el.value.length;
    const before = el.value.slice(0, caret);
    const after = el.value.slice(caret);

    const marker = markers[index];
    // Inherit the marker of this line, or the nearest marked line above it.
    let inherited = markerOf(index);
    if (!inherited) {
      for (let i = index - 1; i >= 0; i -= 1) {
        const above = markers[i];
        if (above?.kind === "bullet") {
          inherited = above.glyph;
          break;
        }
        if (above?.kind === "number") {
          inherited = above.label;
          break;
        }
      }
    }

    const current = marker && marker.kind !== "plain" ? `${markerOf(index)} ${before}` : before;
    const created = inherited ? `${inherited} ${after}` : after;
    const next = [...lines];
    next.splice(index, 1, current, created);
    onChange(renumber(next));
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
      else mergeWithPrevious(index);
      return;
    }

    if (event.key === "Delete" && start === el.value.length) {
      event.preventDefault();
      if (el.value.length === 0 && index === lines.length - 1) removeLine(index);
      else mergeWithNext(index);
    }
  };

  return (
    <ul className={cn("flex flex-col gap-1", className)}>
      {lines.map((line, index) => {
        const marker = markers[index];
        const glyph = markerOf(index);
        const body = marker && marker.kind !== "plain" ? marker.body : line;
        return (
          <li key={index} className="flex items-start gap-2">
            {glyph ? (
              <span
                aria-hidden
                className="min-w-[1.1rem] shrink-0 select-none pt-px text-sm leading-relaxed tabular-nums text-muted-foreground"
              >
                {glyph}
              </span>
            ) : null}
            <AutoTextarea
              ariaLabel={`${ariaLabel} line ${index + 1}`}
              minRows={1}
              value={body}
              textareaRef={(el) => {
                if (el) refs.current.set(index, el);
                else refs.current.delete(index);
              }}
              onKeyDown={(event) => handleKeyDown(index, event)}
              onChange={(value) => setLine(index, value.replace(/\n/g, " "))}
              className="flex-1"
            />
          </li>
        );
      })}
    </ul>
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
}: {
  heading: string;
  onHeadingChange: (heading: string) => void;
  items: string[];
  onItemsChange: (items: string[]) => void;
  placeholder?: string | undefined;
  subHeading?: string | undefined;
  onSubHeadingChange?: ((heading: string) => void) | undefined;
  subItems?: string[] | undefined;
  onSubItemsChange?: ((items: string[]) => void) | undefined;
  subPlaceholder?: string | undefined;
  className?: string | undefined;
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
          />

        </div>
      ) : null}
    </section>
  );
}

import { Download, FileUp, Plus, RotateCcw, Sparkles, Trash2, X } from "lucide-react";
import { useCallback, useEffect, useRef, useState } from "react";

import { AutoTextarea, BlockCard, LineEditor } from "@/components/canvas/BlockCard";
import {
  BLOCK_SPECS,
  emptyCanvas,
  migrateCanvas,
  type BlockId,
  type CanvasSection,
  type LeanCanvas,
} from "@/lib/rtf/canvas";
import { isRtf, parseLeanCanvasRtfWithReport, type ImportReport } from "@/lib/rtf/parse";
import { canvasFileName, serializeLeanCanvasRtf } from "@/lib/rtf/serialize";

const STORAGE_KEY = "lean-canvas-editor:draft";

export default function LeanCanvasEditorPage() {
  const [canvas, setCanvas] = useState<LeanCanvas | null>(null);
  const [fileName, setFileName] = useState<string | null>(null);
  const [report, setReport] = useState<ImportReport | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [dragging, setDragging] = useState(false);
  const [restored, setRestored] = useState(false);
  const inputRef = useRef<HTMLInputElement | null>(null);

  // Restore an in-progress canvas after a refresh.
  useEffect(() => {
    try {
      const raw = window.localStorage.getItem(STORAGE_KEY);
      if (!raw) return;
      const parsed = JSON.parse(raw) as { canvas: unknown; fileName: string | null };
      const migrated = migrateCanvas(parsed?.canvas);
      if (migrated) {
        setCanvas(migrated);
        setFileName(parsed.fileName ?? null);
        setRestored(true);
      }
    } catch {
      // Ignore malformed drafts.
    }
  }, []);

  useEffect(() => {
    if (!canvas) return;
    try {
      window.localStorage.setItem(STORAGE_KEY, JSON.stringify({ canvas, fileName }));
    } catch {
      // Storage may be unavailable (private mode); editing still works.
    }
  }, [canvas, fileName]);

  useEffect(() => {
    if (!canvas) return;
    const handler = (event: BeforeUnloadEvent) => {
      event.preventDefault();
      event.returnValue = "";
    };
    window.addEventListener("beforeunload", handler);
    return () => window.removeEventListener("beforeunload", handler);
  }, [canvas]);

  const loadFile = useCallback(async (file: File) => {
    setError(null);
    const text = await file.text();
    if (!isRtf(text)) {
      setError(
        `"${file.name}" doesn't look like an RTF document. Pick a .rtf file, or start from a blank canvas.`,
      );
      return;
    }
    try {
      const result = parseLeanCanvasRtfWithReport(text);
      setCanvas(result.canvas);
      setReport(result.report);
      setFileName(file.name);
      setRestored(false);
    } catch {
      setError("That RTF file couldn't be read. You can start from a blank canvas instead.");
    }
  }, []);

  const updateBlock = (
    id: BlockId,
    patch: Partial<{ heading: string; items: string[]; subHeading: string; sub: string[] }>,
  ) => {
    setCanvas((prev) =>
      prev
        ? { ...prev, blocks: { ...prev.blocks, [id]: { ...prev.blocks[id], ...patch } } }
        : prev,
    );
  };

  const updateMeta = (key: keyof LeanCanvas["meta"], value: string) => {
    setCanvas((prev) => (prev ? { ...prev, meta: { ...prev.meta, [key]: value } } : prev));
  };

  const updateSection = (index: number, patch: Partial<CanvasSection>) => {
    setCanvas((prev) =>
      prev
        ? {
            ...prev,
            sections: prev.sections.map((section, i) =>
              i === index ? { ...section, ...patch } : section,
            ),
          }
        : prev,
    );
  };

  const addSection = () => {
    setCanvas((prev) =>
      prev ? { ...prev, sections: [...prev.sections, { heading: "", lines: [] }] } : prev,
    );
  };

  const removeSection = (index: number) => {
    setCanvas((prev) =>
      prev ? { ...prev, sections: prev.sections.filter((_, i) => i !== index) } : prev,
    );
  };

  const download = () => {
    if (!canvas) return;
    const rtf = serializeLeanCanvasRtf(canvas);
    const blob = new Blob([rtf], { type: "application/rtf" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = canvasFileName(canvas);
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
  };

  const reset = () => {
    if (!window.confirm("Clear this canvas and start over? Unsaved edits will be lost.")) return;
    window.localStorage.removeItem(STORAGE_KEY);
    setCanvas(null);
    setFileName(null);
    setReport(null);
    setError(null);
    setRestored(false);
  };

  if (!canvas) {
    return (
      <main className="mx-auto flex min-h-screen max-w-3xl flex-col justify-center px-6 py-16">
        <p className="font-mono text-xs uppercase tracking-[0.22em] text-primary">
          Lean Canvas · RTF
        </p>
        <h1 className="mt-4 text-4xl font-semibold tracking-tight text-foreground sm:text-5xl">
          Edit your Lean Canvas, keep the file format.
        </h1>
        <p className="mt-4 max-w-xl text-base leading-relaxed text-muted-foreground">
          Drop in an RTF canvas, rewrite any of the nine blocks, and download a clean RTF you can
          open in Word or Pages. Your text is imported exactly as written — nothing is reworded,
          renumbered or dropped.
        </p>

        <div
          onDragOver={(event) => {
            event.preventDefault();
            setDragging(true);
          }}
          onDragLeave={() => setDragging(false)}
          onDrop={(event) => {
            event.preventDefault();
            setDragging(false);
            const file = event.dataTransfer.files?.[0];
            if (file) void loadFile(file);
          }}
          className={`mt-10 border border-dashed p-10 text-center transition-colors ${
            dragging ? "border-primary bg-accent/60" : "border-border bg-card"
          }`}
        >
          <FileUp className="mx-auto h-6 w-6 text-primary" aria-hidden />
          <p className="mt-3 text-sm font-medium text-foreground">
            Drag an .rtf canvas here, or choose a file
          </p>
          <p className="mt-1 text-xs text-muted-foreground">
            Headings such as “1. Problem” or “Key Metrics” are matched automatically; anything else
            is kept as its own section.
          </p>
          <input
            ref={inputRef}
            type="file"
            accept=".rtf,application/rtf,text/rtf"
            className="hidden"
            onChange={(event) => {
              const file = event.target.files?.[0];
              if (file) void loadFile(file);
            }}
          />
          <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
            <button
              type="button"
              onClick={() => inputRef.current?.click()}
              className="inline-flex items-center gap-2 bg-primary px-4 py-2 text-sm font-medium text-primary-foreground transition-opacity hover:opacity-90"
            >
              <FileUp className="h-4 w-4" aria-hidden /> Choose RTF file
            </button>
            <button
              type="button"
              onClick={() => setCanvas(emptyCanvas())}
              className="inline-flex items-center gap-2 border border-input bg-background px-4 py-2 text-sm font-medium text-foreground transition-colors hover:bg-accent"
            >
              <Sparkles className="h-4 w-4" aria-hidden /> Start blank
            </button>
          </div>
        </div>

        {error ? (
          <p role="alert" className="mt-4 border-l-2 border-destructive pl-3 text-sm text-destructive">
            {error}
          </p>
        ) : null}
      </main>
    );
  }

  return (
    <main className="mx-auto max-w-[1500px] px-4 py-8 sm:px-8">
      <header className="flex flex-wrap items-end justify-between gap-4 border-b border-border pb-6">
        <div className="min-w-0">
          <p className="font-mono text-[0.7rem] uppercase tracking-[0.22em] text-primary">
            {fileName ? `Editing ${fileName}` : "New canvas"}
            {restored ? " · restored draft" : ""}
          </p>
          <AutoTextarea
            ariaLabel="Canvas title"
            minRows={1}
            value={canvas.meta.title}
            onChange={(value) => updateMeta("title", value)}
            placeholder="Lean Canvas"
            className="mt-2 text-3xl font-semibold leading-tight tracking-tight"
            style={{ fontFamily: "var(--font-display)" }}
          />
        </div>
        <div className="flex flex-wrap gap-2">
          <button
            type="button"
            onClick={download}
            className="inline-flex items-center gap-2 bg-primary px-4 py-2 text-sm font-medium text-primary-foreground transition-opacity hover:opacity-90"
          >
            <Download className="h-4 w-4" aria-hidden /> Download RTF
          </button>
          <button
            type="button"
            onClick={() => inputRef.current?.click()}
            className="inline-flex items-center gap-2 border border-input bg-background px-4 py-2 text-sm font-medium text-foreground transition-colors hover:bg-accent"
          >
            <FileUp className="h-4 w-4" aria-hidden /> Replace file
          </button>
          <button
            type="button"
            onClick={reset}
            className="inline-flex items-center gap-2 border border-input bg-background px-3 py-2 text-sm font-medium text-muted-foreground transition-colors hover:bg-accent hover:text-foreground"
          >
            <RotateCcw className="h-4 w-4" aria-hidden /> Clear
          </button>
          <input
            ref={inputRef}
            type="file"
            accept=".rtf,application/rtf,text/rtf"
            className="hidden"
            onChange={(event) => {
              const file = event.target.files?.[0];
              if (file) void loadFile(file);
            }}
          />
        </div>
      </header>

      {report ? <ImportSummary report={report} onDismiss={() => setReport(null)} /> : null}

      <section className="mt-6 grid gap-x-6 gap-y-4 border border-border bg-card p-4 sm:grid-cols-2 lg:grid-cols-4">
        {(
          [
            ["product", "Product"],
            ["date", "Date"],
            ["version", "Version"],
            ["owner", "Owner"],
          ] as const
        ).map(([key, label]) => (
          <label key={key} className="block">
            <span className="text-[0.7rem] font-semibold uppercase tracking-[0.08em] text-muted-foreground">
              {label}
            </span>
            <input
              value={canvas.meta[key]}
              onChange={(event) => updateMeta(key, event.target.value)}
              className="mt-1 w-full border-b border-border bg-transparent pb-1 text-sm text-foreground outline-none focus:border-primary"
            />
          </label>
        ))}
        <label className="block sm:col-span-2 lg:col-span-4">
          <span className="text-[0.7rem] font-semibold uppercase tracking-[0.08em] text-muted-foreground">
            Subtitle
          </span>
          <AutoTextarea
            ariaLabel="Subtitle"
            minRows={1}
            value={canvas.meta.subtitle}
            onChange={(value) => updateMeta("subtitle", value)}
            placeholder="Optional context line under the title"
            className="mt-1 border-b border-border pb-1"
          />
        </label>
      </section>

      <p className="mt-6 text-xs text-muted-foreground">
        One line per point, shown exactly as it appears in the document — keep or change the “1.”
        and “•” markers as you like; they are written back the same way.
      </p>

      <div className="mt-3 grid gap-3 lg:grid-cols-10">
        <Block id="problem" canvas={canvas} onChange={updateBlock} className="lg:col-span-2 lg:row-span-2" />
        <Block id="solution" canvas={canvas} onChange={updateBlock} className="lg:col-span-2" />
        <Block id="uvp" canvas={canvas} onChange={updateBlock} className="lg:col-span-2 lg:row-span-2" />
        <Block id="unfairAdvantage" canvas={canvas} onChange={updateBlock} className="lg:col-span-2" />
        <Block
          id="customerSegments"
          canvas={canvas}
          onChange={updateBlock}
          className="lg:col-span-2 lg:row-span-2"
        />
        <Block id="keyMetrics" canvas={canvas} onChange={updateBlock} className="lg:col-span-2" />
        <Block id="channels" canvas={canvas} onChange={updateBlock} className="lg:col-span-2" />
        <Block id="costStructure" canvas={canvas} onChange={updateBlock} className="lg:col-span-5" />
        <Block id="revenueStreams" canvas={canvas} onChange={updateBlock} className="lg:col-span-5" />
      </div>

      <section className="mt-8">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-border pb-2">
          <div>
            <h2 className="text-sm font-semibold tracking-tight text-foreground">
              Notes and other sections
            </h2>
            <p className="text-xs text-muted-foreground">
              Everything else from the document, kept in its original order with its own headings.
              These are written back after the canvas.
            </p>
          </div>
          <button
            type="button"
            onClick={addSection}
            className="inline-flex items-center gap-2 border border-input bg-background px-3 py-1.5 text-xs font-medium text-foreground transition-colors hover:bg-accent"
          >
            <Plus className="h-3.5 w-3.5" aria-hidden /> Add section
          </button>
        </div>

        {canvas.sections.length === 0 ? (
          <p className="mt-3 text-xs text-muted-foreground">
            No extra sections. Add one for assumptions, riskiest bets or next experiments.
          </p>
        ) : (
          <div className="mt-3 grid gap-3 lg:grid-cols-2">
            {canvas.sections.map((section, index) => (
              <article key={index} className="border border-border bg-card p-4">
                <div className="flex items-center gap-2">
                  <input
                    aria-label={`Section ${index + 1} heading`}
                    value={section.heading}
                    placeholder="Section heading"
                    onChange={(event) => updateSection(index, { heading: event.target.value })}
                    className="w-full bg-transparent text-sm font-semibold tracking-tight text-foreground outline-none placeholder:text-muted-foreground/70"
                  />
                  <button
                    type="button"
                    aria-label={`Remove section ${section.heading || index + 1}`}
                    onClick={() => removeSection(index)}
                    className="text-muted-foreground transition-colors hover:text-destructive"
                  >
                    <Trash2 className="h-4 w-4" aria-hidden />
                  </button>
                </div>
                <LineEditor
                  ariaLabel={`Section ${section.heading || index + 1} content`}
                  minRows={3}
                  className="mt-2"
                  lines={section.lines}
                  placeholder="One line per paragraph…"
                  onChange={(lines) => updateSection(index, { lines })}
                />
              </article>
            ))}
          </div>
        )}
      </section>

      <footer className="py-8 text-xs text-muted-foreground">
        Lean Canvas by Ash Maurya. Your file never leaves this browser.
      </footer>
    </main>
  );
}

function ImportSummary({
  report,
  onDismiss,
}: {
  report: ImportReport;
  onDismiss: () => void;
}) {
  const filled = report.blocks.filter((block) => block.items + block.sub > 0);
  const blockLines = report.blocks.reduce((sum, block) => sum + block.items + block.sub, 0);
  const sectionLines = report.sections.reduce((sum, section) => sum + section.lines, 0);

  return (
    <section className="mt-6 border-l-2 border-primary bg-accent/50 p-4">
      <div className="flex items-start justify-between gap-4">
        <div>
          <h2 className="text-sm font-semibold tracking-tight text-foreground">Import summary</h2>
          <p className="mt-1 text-xs text-muted-foreground">
            {report.paragraphs} paragraphs read · {filled.length} of 9 blocks filled ({blockLines}{" "}
            lines) · {report.sections.length} extra sections ({sectionLines} lines)
            {report.meta.length ? ` · metadata: ${report.meta.join(", ")}` : ""}
          </p>
          <ul className="mt-2 flex flex-wrap gap-x-4 gap-y-1 text-xs text-muted-foreground">
            {report.blocks.map((block) => (
              <li key={block.id}>
                <span className="text-foreground">{BLOCK_SPECS[block.id].label}</span>{" "}
                {block.items}
                {block.sub ? ` (+${block.sub})` : ""}
              </li>
            ))}
          </ul>
          {report.mappedHeadings.length ? (
            <p className="mt-2 text-xs text-muted-foreground">
              Mapped headings: {report.mappedHeadings.map((entry) => entry.heading).join(", ")}
            </p>
          ) : null}
          {report.sections.length ? (
            <ul className="mt-2 flex flex-wrap gap-x-4 gap-y-1 text-xs text-muted-foreground">
              {report.sections.map((section, index) => (
                <li key={index}>
                  <span className="text-foreground">{section.heading || "Untitled section"}</span>{" "}
                  {section.lines}
                </li>
              ))}
            </ul>
          ) : null}
          {report.warnings.length ? (
            <ul className="mt-2 space-y-1 text-xs text-destructive">
              {report.warnings.map((warning) => (
                <li key={warning}>{warning}</li>
              ))}
            </ul>
          ) : null}
          {report.unplaced.length ? (
            <p className="mt-2 text-xs text-destructive">
              {report.unplaced.length} paragraphs could not be placed.
            </p>
          ) : null}
        </div>
        <button
          type="button"
          aria-label="Dismiss import summary"
          onClick={onDismiss}
          className="text-muted-foreground transition-colors hover:text-foreground"
        >
          <X className="h-4 w-4" aria-hidden />
        </button>
      </div>
    </section>
  );
}

function Block({
  id,
  canvas,
  onChange,
  className,
}: {
  id: BlockId;
  canvas: LeanCanvas;
  onChange: (
    id: BlockId,
    patch: Partial<{ heading: string; items: string[]; subHeading: string; sub: string[] }>,
  ) => void;
  className?: string | undefined;
}) {
  const spec = BLOCK_SPECS[id];
  const block = canvas.blocks[id];
  return (
    <BlockCard
      className={className}
      heading={block.heading}
      onHeadingChange={(heading) => onChange(id, { heading })}
      items={block.items}
      placeholder={spec.placeholder}
      onItemsChange={(items) => onChange(id, { items })}
      subHeading={block.subHeading}
      onSubHeadingChange={spec.subLabel ? (subHeading) => onChange(id, { subHeading }) : undefined}
      subItems={block.sub ?? []}
      subPlaceholder={spec.subPlaceholder}
      onSubItemsChange={spec.subLabel ? (sub) => onChange(id, { sub }) : undefined}
    />
  );
}

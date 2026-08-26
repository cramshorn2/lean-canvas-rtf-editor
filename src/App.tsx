import { Download, Eye, EyeOff, FileUp, History, Plus, RotateCcw, Sparkles, Trash2, X } from "lucide-react";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";

import { AutoTextarea, type Baseline, BlockCard, LineEditor } from "@/components/canvas/BlockCard";
import {
  assignLineIds,
  BLOCK_SPECS,
  emptyCanvas,
  type BlockId,
  type CanvasSection,
  type LeanCanvas,
  type Line,
} from "@/lib/rtf/canvas";
import { isRtf, parseLeanCanvasRtfWithReport, type ImportReport } from "@/lib/rtf/parse";
import { canvasFileName, serializeLeanCanvasRtf } from "@/lib/rtf/serialize";
import { parseDocx } from "@/lib/docx/read";
import type { NumberingTable } from "@/lib/docx/numbering";
import type { DocxPackage } from "@/lib/docx/package";
import { allLines, serializeDocx, summarizeChanges } from "@/lib/docx/write";
import { serializeCleanDocx } from "@/lib/docx/base";

/**
 * The .docx package and numbering table the canvas was imported from. Held
 * outside React state (they are large binary structures, not UI state) and
 * deliberately not persisted: after a reload the canvas is restored but the
 * source package is gone, so a .docx export needs the file again.
 */
type DocxSource = {
  pkg: DocxPackage;
  numbering: NumberingTable;
  /** The canvas exactly as imported — the change-tracking baseline. */
  baseline: LeanCanvas;
  existingRevisions: { author: string; kind: "insert" | "delete"; text: string }[];
  comments: { id: string; author: string; text: string }[];
};

function docxFileName(canvas: LeanCanvas): string {
  return canvasFileName(canvas).replace(/\.rtf$/i, "") + ".docx";
}

function saveBlob(data: string | Uint8Array<ArrayBuffer>, type: string, name: string): void {
  const url = URL.createObjectURL(new Blob([data], { type }));
  const link = document.createElement("a");
  link.href = url;
  link.download = name;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

export default function LeanCanvasEditorPage() {
  const [canvas, setCanvas] = useState<LeanCanvas | null>(null);
  const [fileName, setFileName] = useState<string | null>(null);
  const [report, setReport] = useState<ImportReport | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [dragging, setDragging] = useState(false);
  const [savedCanvas, setSavedCanvas] = useState<LeanCanvas | null>(null);
  const [docxSource, setDocxSource] = useState<DocxSource | null>(null);
  /**
   * The canvas exactly as imported, for either format — the change-tracking
   * baseline shown on screen. RTF imports track changes too, even though the
   * RTF export itself stays clean.
   */
  const [baselineCanvas, setBaselineCanvas] = useState<LeanCanvas | null>(null);
  const [trackChanges, setTrackChanges] = useState(true);
  const [showMarkup, setShowMarkup] = useState(true);
  const [author, setAuthor] = useState("Lean Canvas Editor");
  const inputRef = useRef<HTMLInputElement | null>(null);

  // Original text of every imported line, used to mark up edits on screen.
  const baseline = useMemo<Baseline>(() => {
    const map: Baseline = new Map();
    if (!baselineCanvas) return map;
    for (const line of allLines(baselineCanvas)) {
      if (line.src !== undefined) map.set(line.src, line.text);
    }
    return map;
  }, [baselineCanvas]);

  const changes = useMemo(
    () =>
      baselineCanvas && canvas ? summarizeChanges(baselineCanvas, canvas) : null,
    [baselineCanvas, canvas],
  );

  // Nothing is persisted between sessions: each visit starts with the upload
  // screen. `savedCanvas` is the canvas at the last download (or on import), so
  // `dirty` is true the moment the on-screen canvas diverges from it.
  const dirty = useMemo(() => {
    if (!canvas) return false;
    if (!savedCanvas) return true;
    return JSON.stringify(canvas) !== JSON.stringify(savedCanvas);
  }, [canvas, savedCanvas]);

  useEffect(() => {
    if (!dirty) return;
    const handler = (event: BeforeUnloadEvent) => {
      event.preventDefault();
      event.returnValue = "";
    };
    window.addEventListener("beforeunload", handler);
    return () => window.removeEventListener("beforeunload", handler);
  }, [dirty]);

  const loadFile = useCallback(async (file: File) => {
    if (dirty && !window.confirm("You have unsaved changes. Replace the canvas anyway?")) {
      return;
    }
    setError(null);
    const bytes = new Uint8Array(await file.arrayBuffer());
    // Every .docx is a zip, which always starts with the "PK" signature.
    const isZip = bytes[0] === 0x50 && bytes[1] === 0x4b;

    if (isZip) {
      try {
        const result = parseDocx(bytes);
        setCanvas(result.canvas);
        setReport(result.report);
        setDocxSource({
          pkg: result.pkg,
          numbering: result.numbering,
          baseline: structuredClone(result.canvas),
          existingRevisions: result.existingRevisions,
          comments: result.comments,
        });
        setBaselineCanvas(structuredClone(result.canvas));
        setFileName(file.name);
        setSavedCanvas(structuredClone(result.canvas));
      } catch (cause) {
        setError(
          cause instanceof Error
            ? cause.message
            : "That Word document couldn't be read. You can start from a blank canvas instead.",
        );
      }
      return;
    }

    const text = new TextDecoder().decode(bytes);
    if (!isRtf(text)) {
      setError(
        `"${file.name}" doesn't look like an RTF or Word document. Pick a .rtf or .docx file, or start from a blank canvas.`,
      );
      return;
    }
    try {
      const result = parseLeanCanvasRtfWithReport(text);
      // RTF paragraphs carry no ids, so stamp them here: that is what makes
      // on-screen change tracking work for RTF imports too.
      const imported = assignLineIds(result.canvas);
      setCanvas(imported);
      setReport(result.report);
      setDocxSource(null);
      setBaselineCanvas(structuredClone(imported));
      setFileName(file.name);
      setSavedCanvas(structuredClone(imported));
    } catch {
      setError("That RTF file couldn't be read. You can start from a blank canvas instead.");
    }
  }, [dirty]);

  const updateBlock = (
    id: BlockId,
    patch: Partial<{ heading: string; items: Line[]; subHeading: string; sub: Line[] }>,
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
    // RTF exports stay clean — revisions are a .docx feature.
    saveBlob(serializeLeanCanvasRtf(canvas), "application/rtf", canvasFileName(canvas));
    setSavedCanvas(structuredClone(canvas));
  };

  const downloadDocx = () => {
    if (!canvas) return;
    try {
      const data = docxSource
        ? serializeDocx({
            pkg: docxSource.pkg,
            numbering: docxSource.numbering,
            baseline: docxSource.baseline,
            canvas,
            options: {
              author: author.trim() || "Lean Canvas Editor",
              date: new Date().toISOString().replace(/\.\d+Z$/, "Z"),
              track: trackChanges,
            },
          })
        : serializeCleanDocx(canvas);
      saveBlob(
        // Copy into a plain ArrayBuffer-backed view for Blob.
        new Uint8Array(data),
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        docxFileName(canvas),
      );
      setSavedCanvas(structuredClone(canvas));
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "The Word export failed.");
    }
  };

  const reset = () => {
    if (!window.confirm("Clear this canvas and start over? Unsaved edits will be lost.")) return;
    setCanvas(null);
    setFileName(null);
    setDocxSource(null);
    setBaselineCanvas(null);
    setSavedCanvas(null);
    setReport(null);
    setError(null);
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
          Drop in an RTF or Word canvas, rewrite any of the nine blocks, and download it again —
          Word files come back with your edits as real tracked changes. Your text is imported
          exactly as written: nothing is reworded, renumbered or dropped.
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
            Drag an .rtf or .docx canvas here, or choose a file
          </p>
          <p className="mt-1 text-xs text-muted-foreground">
            Headings such as “1. Problem” or “Key Metrics” are matched automatically; anything else
            is kept as its own section.
          </p>
          <input
            ref={inputRef}
            type="file"
            accept=".rtf,.docx,application/rtf,text/rtf,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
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
              <FileUp className="h-4 w-4" aria-hidden /> Choose file
            </button>
            <button
              type="button"
              onClick={() => {
                if (
                  dirty &&
                  !window.confirm("You have unsaved changes. Start a blank canvas anyway?")
                ) {
                  return;
                }
                const fresh = emptyCanvas();
                setCanvas(fresh);
                setSavedCanvas(fresh);
              }}
              className="inline-flex items-center gap-2 border border-input bg-background px-4 py-2 text-sm font-medium text-foreground transition-colors hover:bg-accent"
            >
              <Sparkles className="h-4 w-4" aria-hidden /> Start blank
            </button>
          </div>
        </div>

        <div className="mt-6 flex flex-wrap items-center gap-2">
          <button
            type="button"
            disabled
            className="inline-flex cursor-not-allowed items-center gap-2 bg-primary px-4 py-2 text-sm font-medium text-primary-foreground opacity-40"
          >
            <Download className="h-4 w-4" aria-hidden /> Download RTF
          </button>
          <button
            type="button"
            disabled
            className="inline-flex cursor-not-allowed items-center gap-2 bg-foreground px-4 py-2 text-sm font-medium text-background opacity-40"
          >
            <Download className="h-4 w-4" aria-hidden /> Download DOCX
          </button>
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
            onClick={downloadDocx}
            className="inline-flex items-center gap-2 bg-foreground px-4 py-2 text-sm font-medium text-background transition-opacity hover:opacity-90"
          >
            <Download className="h-4 w-4" aria-hidden />
            {docxSource && trackChanges ? "Download DOCX (tracked)" : "Download DOCX"}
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
            accept=".rtf,.docx,application/rtf,text/rtf,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            className="hidden"
            onChange={(event) => {
              const file = event.target.files?.[0];
              if (file) void loadFile(file);
            }}
          />
        </div>
      </header>

      {baselineCanvas ? (
        <ChangeBar
          changes={changes}
          format={docxSource ? "docx" : "rtf"}
          trackChanges={trackChanges}
          onTrackChangesChange={setTrackChanges}
          author={author}
          onAuthorChange={setAuthor}
          existingRevisions={docxSource?.existingRevisions ?? []}
          comments={docxSource?.comments ?? []}
          markup={showMarkup}
          onMarkupChange={setShowMarkup}
        />
      ) : null}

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
        <Block id="problem" canvas={canvas} onChange={updateBlock} baseline={baseline} showChanges={showMarkup} className="lg:col-span-2 lg:row-span-2" />
        <Block id="solution" canvas={canvas} onChange={updateBlock} baseline={baseline} showChanges={showMarkup} className="lg:col-span-2" />
        <Block id="uvp" canvas={canvas} onChange={updateBlock} baseline={baseline} showChanges={showMarkup} className="lg:col-span-2 lg:row-span-2" />
        <Block id="unfairAdvantage" canvas={canvas} onChange={updateBlock} baseline={baseline} showChanges={showMarkup} className="lg:col-span-2" />
        <Block
          id="customerSegments"
          canvas={canvas}
          onChange={updateBlock}
          baseline={baseline}
          showChanges={showMarkup}
          className="lg:col-span-2 lg:row-span-2"
        />
        <Block id="keyMetrics" canvas={canvas} onChange={updateBlock} baseline={baseline} showChanges={showMarkup} className="lg:col-span-2" />
        <Block id="channels" canvas={canvas} onChange={updateBlock} baseline={baseline} showChanges={showMarkup} className="lg:col-span-2" />
        <Block id="costStructure" canvas={canvas} onChange={updateBlock} baseline={baseline} showChanges={showMarkup} className="lg:col-span-5" />
        <Block id="revenueStreams" canvas={canvas} onChange={updateBlock} baseline={baseline} showChanges={showMarkup} className="lg:col-span-5" />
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
                  baseline={baseline}
                  showChanges={showMarkup}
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

/**
 * Change-tracking controls, shown for any imported source with a baseline: a
 * live count of the edits made since import, plus a toggle that switches the
 * inline markup (strikethroughs and underlines) in the canvas on and off; the
 * coloured change indicators in the left border stay on either way. For a
 * .docx source it also offers the author name recorded on each revision and a
 * switch for exporting tracked or already-applied changes; revisions and
 * comments already in the file are listed as context.
 */
function ChangeBar({
  changes,
  format,
  trackChanges,
  onTrackChangesChange,
  author,
  onAuthorChange,
  existingRevisions,
  comments,
  markup,
  onMarkupChange,
}: {
  changes: { added: number; removed: number; modified: number } | null;
  format: "rtf" | "docx";
  trackChanges: boolean;
  onTrackChangesChange: (value: boolean) => void;
  author: string;
  onAuthorChange: (value: string) => void;
  existingRevisions: { author: string; kind: "insert" | "delete"; text: string }[];
  comments: { id: string; author: string; text: string }[];
  markup: boolean;
  onMarkupChange: (value: boolean) => void;
}) {
  const total = changes ? changes.added + changes.removed + changes.modified : 0;
  return (
    <section className="mt-6 border border-border bg-card p-4">
      <div className="flex flex-wrap items-center justify-between gap-4">
        <div className="flex items-center gap-3">
          <History className="h-4 w-4 text-primary" aria-hidden />
          <div>
            <h2 className="text-sm font-semibold tracking-tight text-foreground">
              {format === "docx"
                ? "Tracking changes against the uploaded Word file"
                : "Tracking changes against the uploaded RTF file"}
            </h2>
            <p className="mt-0.5 text-xs text-muted-foreground">
              {total === 0
                ? "No edits yet — your export will match the original."
                : [
                    changes?.added ? `${changes.added} added` : null,
                    changes?.modified ? `${changes.modified} changed` : null,
                    changes?.removed ? `${changes.removed} deleted` : null,
                  ]
                    .filter(Boolean)
                    .join(" · ")}
            </p>
          </div>
        </div>
        <div className="flex flex-wrap items-center gap-4">
          <button
            type="button"
            onClick={() => onMarkupChange(!markup)}
            aria-pressed={markup}
            className="inline-flex items-center gap-2 border border-input bg-background px-3 py-2 text-sm font-medium text-foreground transition-colors hover:bg-accent"
          >
            {markup ? (
              <EyeOff className="h-4 w-4" aria-hidden />
            ) : (
              <Eye className="h-4 w-4" aria-hidden />
            )}
            {markup ? "Markup on" : "Markup off"}
          </button>
          {format === "docx" ? (
            <label className="flex items-center gap-2 text-xs text-muted-foreground">
              Author
              <input
                value={author}
                onChange={(event) => onAuthorChange(event.target.value)}
                className="w-40 border-b border-border bg-transparent pb-1 text-sm text-foreground outline-none focus:border-primary"
              />
            </label>
          ) : null}
          {format === "docx" ? (
            <label className="flex items-center gap-2 text-xs text-foreground">
              <input
                type="checkbox"
                checked={trackChanges}
                onChange={(event) => onTrackChangesChange(event.target.checked)}
                className="h-4 w-4 accent-primary"
              />
              Export as Word tracked changes
            </label>
          ) : (
            <p className="text-xs text-muted-foreground">
              RTF export stays clean — on-screen markup is for editing only.
            </p>
          )}
        </div>
      </div>

      <div className="mt-3 flex flex-wrap gap-4 text-xs text-muted-foreground">
        <span className="text-change-insert underline decoration-1 underline-offset-2">
          Insertions
        </span>
        <span className="text-change-delete line-through">Deletions</span>
        {format === "docx" && existingRevisions.length ? (
          <span>
            {existingRevisions.length} revision{existingRevisions.length === 1 ? "" : "s"} already in
            the file (by {[...new Set(existingRevisions.map((r) => r.author))].join(", ")}) are kept
          </span>
        ) : null}
        {format === "docx" && comments.length ? (
          <span>
            {comments.length} comment{comments.length === 1 ? "" : "s"} kept:{" "}
            {comments.map((comment) => `${comment.author}: ${comment.text}`).join(" | ")}
          </span>
        ) : null}
      </div>
    </section>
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
  baseline,
  showChanges,
}: {
  id: BlockId;
  canvas: LeanCanvas;
  onChange: (
    id: BlockId,
    patch: Partial<{ heading: string; items: Line[]; subHeading: string; sub: Line[] }>,
  ) => void;
  className?: string | undefined;
  baseline?: Baseline | undefined;
  showChanges?: boolean | undefined;
}) {
  const spec = BLOCK_SPECS[id];
  const block = canvas.blocks[id];
  return (
    <BlockCard
      className={className}
      baseline={baseline}
      showChanges={showChanges}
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

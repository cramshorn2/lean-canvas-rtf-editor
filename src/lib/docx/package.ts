import { unzipSync, zipSync } from "fflate";

/**
 * A .docx is a zip of XML parts. We keep every entry of the original package so
 * that exporting can rewrite only `word/document.xml` and leave styles,
 * numbering, fonts, comments and section setup exactly as they were.
 */
export type DocxPackage = {
  entries: Record<string, Uint8Array>;
};

const decoder = new TextDecoder("utf-8");
const encoder = new TextEncoder();

export function readPackage(data: Uint8Array): DocxPackage {
  return { entries: unzipSync(data) };
}

export function writePackage(pkg: DocxPackage): Uint8Array {
  // mtime is fixed so repeated exports of an unchanged canvas are byte-stable.
  return zipSync(pkg.entries, { mtime: new Date("1980-01-01T00:00:00Z") });
}

export function readPart(pkg: DocxPackage, path: string): string | null {
  const entry = pkg.entries[path];
  return entry ? decoder.decode(entry) : null;
}

export function writePart(pkg: DocxPackage, path: string, xml: string): void {
  pkg.entries[path] = encoder.encode(xml);
}

export function hasPart(pkg: DocxPackage, path: string): boolean {
  return Object.prototype.hasOwnProperty.call(pkg.entries, path);
}

export function clonePackage(pkg: DocxPackage): DocxPackage {
  const entries: Record<string, Uint8Array> = {};
  for (const [key, value] of Object.entries(pkg.entries)) {
    entries[key] = value.slice();
  }
  return { entries };
}

/** A .docx always contains this part; used to sanity-check an upload. */
export function looksLikeDocx(pkg: DocxPackage): boolean {
  return hasPart(pkg, "word/document.xml");
}

export { decoder as xmlDecoder, encoder as xmlEncoder };

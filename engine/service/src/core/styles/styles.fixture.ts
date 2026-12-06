// Hand-written packages for the style tests: wml/docx.fixture.ts's package with a theme part and a settings part added
// on request, and the runs the core reads from them with their effective properties.
import { strToU8, unzipSync, zipSync, strFromU8 } from "fflate";
import { DEFAULT_LIMITS, openPackage } from "../opc/index.ts";
import { docx, type FixtureParts } from "../wml/docx.fixture.ts";
import { readDocument, type Piece, type WBlock, type WDoc } from "../wml/index.ts";
import type { RunProps } from "./props.ts";

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

export interface ThemedParts extends FixtureParts {
  /** The children of a:fontScheme. */
  readonly fontScheme?: string;
  /** The children of w:settings. */
  readonly settings?: string;
}

/** A theme font collection: its Latin, East Asian and complex-script typefaces and a:font entries by script. */
export function fonts(
  latin: string,
  ea = "",
  cs = "",
  scripts: Record<string, string> = {},
): string {
  const entries = Object.entries(scripts)
    .map(([script, face]) => `<a:font script="${script}" typeface="${face}"/>`)
    .join("");
  return `<a:latin typeface="${latin}"/><a:ea typeface="${ea}"/><a:cs typeface="${cs}"/>${entries}`;
}

function addPart(
  files: Record<string, Uint8Array>,
  name: string,
  type: string,
  rel: string,
  xml: string,
): void {
  const types = strFromU8(files["[Content_Types].xml"] ?? new Uint8Array());
  files["[Content_Types].xml"] = strToU8(
    types.replace(
      "</Types>",
      `<Override PartName="/word/${name}" ContentType="application/vnd.openxmlformats-officedocument.${type}"/></Types>`,
    ),
  );
  const relsName = "word/_rels/document.xml.rels";
  const rels = strFromU8(files[relsName] ?? new Uint8Array());
  files[relsName] = strToU8(
    rels.replace(
      "</Relationships>",
      `<Relationship Id="rT${name.length}" Type="${REL}/${rel}" Target="${name}"/></Relationships>`,
    ),
  );
  files[`word/${name}`] = strToU8(`${DECL}${xml}`);
}

export function themedDocx(parts: ThemedParts): Uint8Array {
  const files = unzipSync(docx(parts));
  if (parts.fontScheme !== undefined)
    addPart(
      files,
      "theme/theme1.xml",
      "theme+xml",
      "theme",
      `<a:theme ${A} name="T"><a:themeElements><a:fontScheme name="T">${parts.fontScheme}</a:fontScheme></a:themeElements></a:theme>`,
    );
  if (parts.settings !== undefined)
    addPart(
      files,
      "settings.xml",
      "wordprocessingml.settings+xml",
      "settings",
      `<w:settings ${W}>${parts.settings}</w:settings>`,
    );
  return zipSync(files, { level: 6, mtime: new Date("2026-01-01T00:00:00Z") });
}

export function wdocOf(parts: ThemedParts): WDoc {
  const opened = openPackage(themedDocx(parts), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return readDocument(opened.doc);
}

function texts(pieces: readonly Piece[], out: { text: string; props: RunProps }[]): void {
  for (const p of pieces) {
    if (p.k === "text") out.push({ text: p.text, props: p.props });
    else if (p.k === "link" || p.k === "control") texts(p.children, out);
    else if (p.k === "field") texts(p.result, out);
  }
}

function blockTexts(blocks: readonly WBlock[], out: { text: string; props: RunProps }[]): void {
  for (const b of blocks) {
    if (b.k === "p") texts(b.pieces, out);
    else if (b.k === "sdt") blockTexts(b.blocks, out);
    else for (const row of b.rows) for (const c of row.cells) blockTexts(c.blocks, out);
  }
}

/** Every text piece of the body in reading order, with its effective properties. */
export function bodyRuns(parts: ThemedParts): { text: string; props: RunProps }[] {
  const out: { text: string; props: RunProps }[] = [];
  blockTexts(wdocOf(parts).stories[0]?.blocks ?? [], out);
  return out;
}

/** The effective properties of the body's text `text`. */
export function propsOf(parts: ThemedParts, text: string): RunProps | undefined {
  return bodyRuns(parts).find((r) => r.text === text)?.props;
}

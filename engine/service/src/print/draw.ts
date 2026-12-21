// A Word file, workbook or deck drawn as PDF pages with the print settings asked: the kind's own drawing, then what
// every drawing says: its page count, what drew it (the PDF's own producer), and each face drawn with another. A
// drawing with no page is refused, never written.
import type { OfficeConverter } from "@agentic-office/contracts/render";
import type { PrintSettings } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage } from "../core/opc/index.ts";
import { openObjects } from "../core/pdf/objects/index.ts";
import { pageTree, resolve, textString } from "../core/pdf/read/index.ts";
import { dictOf } from "../core/pdf/objects/index.ts";
import type { DrawRefused, Drew } from "./convert.ts";
import { drawDeck, type DeckDrawn } from "./deck.ts";
import { faceSwaps, facesDrawn, facesNamed, type FaceSwap } from "./fonts.ts";
import { drawWorkbook, type WorkbookDrawn } from "./sheet.ts";
import { drawWord, type WordDrawn } from "./word.ts";

export type KindDrawn = DeckDrawn | WorkbookDrawn | WordDrawn;

export interface Drawn {
  readonly pdf: Uint8Array;
  readonly pages: number;
  /** The PDF's own producer, as "LibreOffice 24.2"; null when it names none. */
  readonly producer: string | null;
  readonly faces: readonly FaceSwap[];
  readonly facts: KindDrawn;
}

export type DrawnResult = { readonly ok: true; readonly drawn: Drawn } | DrawRefused;

async function kindDrawn(
  source: { readonly name: string; readonly bytes: Uint8Array },
  settings: PrintSettings,
  converter: OfficeConverter,
  deadlineMs: number,
): Promise<Drew<KindDrawn>> {
  if (settings.kind === "deck") return drawDeck(source, settings, converter, deadlineMs);
  if (settings.kind === "workbook") return drawWorkbook(source, settings, converter, deadlineMs);
  return drawWord(source, settings, converter, deadlineMs);
}

export async function drawSource(
  source: { readonly name: string; readonly bytes: Uint8Array },
  settings: PrintSettings,
  converter: OfficeConverter,
  deadlineMs: number,
): Promise<DrawnResult> {
  const drew = await kindDrawn(source, settings, converter, deadlineMs);
  if (!drew.ok) return drew;
  const opened = await openObjects(drew.pdf);
  if (!opened.ok) return { ok: false, why: "unreadable", detail: "the drawing does not read as a PDF" };
  const pages = pageTree(opened.doc).length;
  if (pages === 0) return { ok: false, why: "no_pages", detail: "the drawing has no page" };
  const info = dictOf(resolve(opened.doc, dictOf(opened.doc.trailer)?.get("Info")));
  const made = resolve(opened.doc, info?.get("Producer"));
  const producer = made?.t === "str" ? textString(made.v) : null;
  const pkg = openPackage(source.bytes, DEFAULT_LIMITS, ["presentation", "spreadsheet", "wordprocessing"]);
  const faces = pkg.ok ? faceSwaps(facesNamed(pkg.doc), facesDrawn(drew.pdf)) : [];
  return { ok: true, drawn: { pdf: drew.pdf, pages, producer, faces, facts: drew.facts } };
}

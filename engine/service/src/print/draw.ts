// A Word file, workbook or deck drawn as PDF pages with the print settings asked: the kind's own drawing, then what
// every drawing says: its page count, what drew it (the PDF's own producer), and each face drawn with another. A
// drawing with no page is refused, never written.
import { NO_PDFIUM, type PdfEngine } from "@agentic-office/contracts";
import type { OfficeConverter } from "@agentic-office/contracts/render";
import type { PrintSettings } from "@agentic-office/types";
import { openObjects } from "../core/pdf/objects/index.ts";
import { pageTree, resolve, textString } from "../core/pdf/read/index.ts";
import { dictOf } from "../core/pdf/objects/index.ts";
import type { DrawRefused, Drew } from "./convert.ts";
import { drawDeck, type DeckDrawn } from "./deck.ts";
import { drawPicture, type PictureDrawn } from "./picture.ts";
import { drawWorkbook, type WorkbookDrawn } from "./sheet.ts";
import { drawTools, type DrawTools } from "./tools.ts";
import { drawWord, type WordDrawn } from "./word.ts";

export type KindDrawn = DeckDrawn | WorkbookDrawn | WordDrawn;
/** What a file LibreOffice draws is drawn with; a picture is placed by picture.ts. */
type OfficeSettings = Exclude<PrintSettings, { readonly kind: "picture" }>;

export interface Drawn {
  readonly pdf: Uint8Array;
  readonly pages: number;
  /** The PDF's own producer, as "LibreOffice 24.2"; null when it names none. */
  readonly producer: string | null;
  readonly facts: KindDrawn | PictureDrawn;
}

export type DrawnResult = { readonly ok: true; readonly drawn: Drawn } | DrawRefused;

async function kindDrawn(
  source: { readonly name: string; readonly bytes: Uint8Array },
  settings: OfficeSettings,
  tools: DrawTools,
): Promise<Drew<KindDrawn>> {
  if (settings.kind === "deck") return drawDeck(source, settings, tools);
  if (settings.kind === "workbook") return drawWorkbook(source, settings, tools);
  return drawWord(source, settings, tools);
}

/**
 * `engine` reads the drawing's words; with none, nothing is said of what it lacks and no notes go on past a page. A
 * picture needs neither it nor the converter, and is placed as one that joins no other pages.
 */
export async function drawSource(
  source: { readonly name: string; readonly bytes: Uint8Array },
  settings: PrintSettings,
  converter: OfficeConverter,
  deadlineMs: number,
  engine: PdfEngine = NO_PDFIUM,
): Promise<DrawnResult> {
  if (settings.kind === "picture") {
    const p = drawPicture(source.bytes, settings, null);
    return p.ok ? p : { ok: false, why: "unreadable", detail: p.why };
  }
  const drew = await kindDrawn(source, settings, drawTools(converter, engine, deadlineMs));
  if (!drew.ok) return drew;
  const opened = await openObjects(drew.pdf);
  if (!opened.ok) return { ok: false, why: "unreadable", detail: "the drawing does not read as a PDF" };
  const pages = pageTree(opened.doc).length;
  if (pages === 0) return { ok: false, why: "no_pages", detail: "the drawing has no page" };
  const info = dictOf(resolve(opened.doc, dictOf(opened.doc.trailer)?.get("Info")));
  const made = resolve(opened.doc, info?.get("Producer"));
  const producer = made?.t === "str" ? textString(made.v) : null;
  return { ok: true, drawn: { pdf: drew.pdf, pages, producer, facts: drew.facts } };
}

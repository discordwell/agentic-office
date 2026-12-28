// A workbook's save in memory: each of its turns opens the workbook session over the bytes as the last one left them,
// on a door and a side store that end with the call.
import {
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  docRender,
  NO_ATTACHMENTS,
  NO_FONTS,
  NO_PDFIUM,
  NO_PDFJS,
  NO_RENDERER,
  WORKBOOK_TABLE,
  withClosing,
  type DocPolicy,
} from "@agentic-office/contracts";
import { newId, type Clock, type ToolActor } from "@agentic-office/ids";
import { SideStore } from "@agentic-office/runtime/ao";
import { DEFAULT_LIMITS } from "@agentic-office/service/core";
import { openSheetSession } from "@agentic-office/service/engine";
import { layoutOf, type OpenTurn, type WorkbookLayout } from "@agentic-office/service/folder/xlsx";
import { callRenderer } from "@agentic-office/tools";
import { regexRunner } from "@agentic-office/tools/regex";
import type { CallId, TurnId } from "@agentic-office/types";
import { MemoryDoor } from "../door.ts";
import { ENTROPY } from "../file.ts";
import type { OpenFile } from "../open.ts";
import { calculator } from "./calculator.ts";
import { linesBeside, linesOf, type Laid } from "./lines.ts";
import { bookIn, type Book } from "./open.ts";

const NAME = "file.xlsx";
const RENDER = callRenderer("mcp", withClosing([...WORKBOOK_TABLE, docRender], "built"));

/** The file as a turn leaves it. */
export interface InMemory {
  readonly file: OpenFile;
  readonly book: Book;
  readonly layout: WorkbookLayout;
  /** Every line, made as they are first asked for. */
  readonly lines: readonly Laid[];
  /** Those that say nothing of a cell's value or look. */
  readonly beside: readonly Laid[];
}

/** A file's workbook laid out, once for as long as the file is held. */
export const inMemory = (file: OpenFile, book: Book): InMemory =>
  file.held("workbook layout", () => {
    const layout = layoutOf(NAME, book);
    return {
      file,
      book,
      layout,
      get lines() {
        return file.held("workbook lines", () => linesOf(layout));
      },
      get beside() {
        return file.held("workbook lines beside", () => linesBeside(layout));
      },
    };
  });

/** A save whose file would not pass ao's own check of it: nothing is given back. */
export class CheckFailed extends Error {}

export interface Writing {
  /** Whose name new comments carry. */
  readonly author: string;
  readonly now: Date;
  readonly onlyAsked: boolean;
  /** The milliseconds the formulas still have. */
  readonly left: () => number;
}

export async function openTurn({ author, now, onlyAsked, left }: Writing, from: InMemory): Promise<OpenTurn<InMemory>> {
  const clock: Clock = { now: () => now };
  const id = newId<"file">(clock, ENTROPY);
  const door = new MemoryDoor({ id, open: from.file }, NAME);
  const policy: DocPolicy = {
    modeOf: () => "direct",
    protectedParts: () => [],
    docArm: () => CONTROL_SWITCHES,
    sheetView: () => CONTROL_SHEET_VIEW,
    // An edit by address says what the cell is to hold, not what it held.
    sheetArm: () => ({ ...CONTROL_SHEET_ARM, expect: "optional" }),
    deckView: () => CONTROL_DECK_VIEW,
    deckArm: () => CONTROL_DECK_ARM,
    pdfView: () => CONTROL_PDF_VIEW,
    pdfArm: () => CONTROL_PDF_ARM,
    maxOpsPerTurn: Number.MAX_SAFE_INTEGER,
    closing: "built",
    calcDeadlineMs: left,
    widenCutText: false,
    onlyAskedLayout: onlyAsked,
    wholeSave: true,
  };
  const actor: ToolActor = { principal: "local", kind: "person", author };
  const s = openSheetSession(
    {
      door,
      sidecar: new SideStore({ load: () => Promise.resolve(null), save: () => Promise.resolve() }, now),
      entropy: ENTROPY,
      clock,
      policy,
      limits: DEFAULT_LIMITS,
      regex: regexRunner,
      calculator: calculator(),
      fonts: NO_FONTS,
      renderer: NO_RENDERER,
      attachments: NO_ATTACHMENTS,
      pdfium: NO_PDFIUM,
      pdfjs: NO_PDFJS,
    },
    newId<"session">(clock, ENTROPY),
    "turn-1" as TurnId,
    actor,
  );
  let calls = 0;
  return {
    s,
    file: id,
    render: RENDER,
    call: () => `change-${++calls}` as CallId,
    async close() {
      const { documents } = await s.closeTurn("end_of_turn");
      if (documents.some((d) => d.applied === "failed_checks")) throw new CheckFailed();
      const { bytes } = door.now();
      if (bytes === from.file.bytes) return from;
      const opened = bookIn(bytes);
      if (!opened.ok) throw new CheckFailed(opened.refused.said);
      return inMemory(opened.file, opened.book);
    },
    end: () => Promise.resolve(),
  };
}

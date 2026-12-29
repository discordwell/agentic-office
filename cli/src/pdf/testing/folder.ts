// The folder of a PDF laid out and saved in memory, as `ao open` and `ao save` do it on a disk: the texts of its files,
// edited, held against what they were, sent to one turn of the PDF session, and what the receipt says of it.
import { createHash } from "node:crypto";
import { NO_ATTACHMENTS, NO_CALCULATOR, NO_FONTS, NO_RENDERER, PDF_TABLE, withClosing } from "@agentic-office/contracts";
import { MemoryDoor } from "@agentic-office/calls/door";
import { ENTROPY } from "@agentic-office/calls/file";
import type { ContentHash } from "@agentic-office/files";
import { policyOf } from "@agentic-office/host/session";
import { newId } from "@agentic-office/ids";
import { SideStore } from "@agentic-office/runtime/ao";
import { pdfiumEngine, pdfiumHere } from "@agentic-office/runtime/pdf";
import { fieldsDiff, notesDiff } from "@agentic-office/service/ao/pdf";
import { DEFAULT_LIMITS } from "@agentic-office/service/core";
import { openPdfSession } from "@agentic-office/service/engine";
import { callRenderer } from "@agentic-office/tools";
import { regexRunner } from "@agentic-office/tools/regex";
import type { CallId, TurnId } from "@agentic-office/types";
import type { PdfTurn } from "../engine.ts";
import { wholeProjection } from "../engine.ts";
import { layoutOf, type Layout } from "../folder.ts";
import { keptLines } from "../lines.ts";
import { pdfReceipt } from "../receipt.ts";
import { sendFills, sendNotes, sendStamps } from "../send.ts";

const DAY = new Date("2027-03-02T09:00:00Z");
const pdfium = pdfiumEngine(pdfiumHere());

const clock = { now: () => DAY };
/** What the folder keeps beside its files: which file it is of, and the anchors its lines have. */
interface Side {
  readonly id: ReturnType<typeof newId<"file">>;
  readonly sidecar: SideStore;
}
const side = (): Side => ({ id: newId<"file">(clock, ENTROPY), sidecar: new SideStore({ load: () => Promise.resolve(null), save: () => Promise.resolve() }, DAY) });

/** A turn on a file in memory; `file`: the file as its writes have left it. */
function turnOn(bytes: Uint8Array, { id, sidecar }: Side, author: string): PdfTurn & { file(): Uint8Array } {
  const door = new MemoryDoor({ id, open: { bytes, hash: createHash("sha256").update(bytes).digest("hex") as ContentHash } }, "file.pdf");
  const engines = { calculator: NO_CALCULATOR, fonts: NO_FONTS, renderer: NO_RENDERER, attachments: NO_ATTACHMENTS, pdfium, pdfjs: null };
  const s = openPdfSession(
    { door, sidecar, entropy: ENTROPY, clock, policy: { ...policyOf("direct", [], null, false, author), wholeRead: true }, limits: DEFAULT_LIMITS, regex: regexRunner, ...engines },
    newId<"session">(clock, ENTROPY),
    "turn-1" as TurnId,
    { principal: "local", kind: "agent", author },
  );
  let calls = 0;
  return { s, door: door as never, render: callRenderer("mcp", withClosing(PDF_TABLE, "built")), call: () => `ao-1-${++calls}` as CallId, close: async () => void (await s.closeTurn("end_of_turn")), file: () => door.now().bytes };
}

export interface Folder {
  readonly bytes: Uint8Array;
  readonly side: Side;
  readonly layout: Layout;
  /** The text of a file of the folder. */
  text(path: string): string;
  /** The first line of fields.md, notes.md or a page's file that has these words. */
  line(path: string, words: string): string;
}
const laidOut = async (t: PdfTurn): Promise<Layout> => layoutOf("Form.pdf", "v", await wholeProjection(t), { ink: new Map(), from: [] });
/** `kept`: the texts in place of the layout's own. */
function folder(bytes: Uint8Array, side: Side, layout: Layout, kept: ReadonlyMap<string, string> = new Map()): Folder {
  const text = (path: string): string => kept.get(path) ?? layout.files.get(path)?.text ?? "";
  return { bytes, side, layout, text, line: (path, words) => text(path).split("\n").find((l) => l.includes(words)) ?? "" };
}

/** The folder of a file, as an open lays it out. */
export async function opened(bytes: Uint8Array): Promise<Folder> {
  const own = side();
  const t = turnOn(bytes, own, "");
  return folder(bytes, own, await laidOut(t).finally(() => t.close()));
}

export interface Saved extends Folder {
  /** What the save says, and what it leaves for the next one. */
  readonly said: string;
  readonly left: readonly string[];
  /** The code of each line that the session refused, and what the folder itself could not read. */
  readonly refused: readonly string[];
  readonly problems: readonly string[];
}
/** The folder saved with these edits: a list of lines is put at the end of its file, and a function gets the text. */
export async function saved(f: Folder, edits: { readonly fields?: Edit; readonly notes?: Edit }, author = ""): Promise<Saved> {
  const { base } = f.layout;
  const [fieldsNow, notesNow] = [edited(f.text("fields.md"), edits.fields), edited(f.text("notes.md"), edits.notes)];
  const [fd, nd] = [fieldsDiff(fieldsNow, base.fields), notesDiff(notesNow, base.notes, base.stamps ?? { entries: [], of: 0 })];
  const t = turnOn(f.bytes, f.side, author);
  const read = await t.s.read({ part: "facts" }, t.call(), t.render);
  if ("outcome" in read) throw new Error(read.reason.code);
  const fills = await sendFills(t, fd.fills, read.projection.facts.draft);
  const notes = await sendNotes(t, [...fd.places, ...nd.notes], fills.draft);
  const stamps = await sendStamps(t, nd.stamps, notes.draft);
  await t.s.closeTurn("end_of_turn");
  const layout = await laidOut(t).finally(() => t.close());
  const problems = [...fd.problems, ...nd.problems];
  const { lineOf, laid, texts } = keptLines({ fieldsNow, notesNow, layout, problems, fills, notes, stamps });
  const receipt = pdfReceipt({ name: "Form.pdf", fills, notes, stamps, problems, gone: fd.gone, entries: base.fields, lineOf, laid, author, now: null, worded: [] });
  return { ...folder(t.file(), f.side, layout, texts), said: receipt.text, left: receipt.left, refused: [...fills.refused, ...notes.refused, ...stamps.refused].map((r) => r.reason.code), problems: problems.map((p) => p.why) };
}
/** The last object of a file that has these words, on one line, or "". */
export const objectWith = (bytes: Uint8Array, words: string): string =>
  Buffer.from(bytes).toString("latin1").split("endobj").findLast((o) => o.replace(/\s+/gu, " ").includes(words))?.replace(/\s+/gu, " ") ?? "";
/** fields.md with these values after the colon of the lines that have these words. */
export const fill = (values: Readonly<Record<string, string>>) => (text: string): string =>
  text.split("\n").map((l) => {
    const words = Object.keys(values).find((w) => l.startsWith("{") && l.includes(w));
    return words === undefined ? l : `${/^\{[^}]*\}(?:[^:[]|:(?! )|\[[^\]]*\])*:/u.exec(l)?.[0]} ${values[words]}`;
  }).join("\n");
type Edit = readonly string[] | ((text: string) => string);
const edited = (text: string, edit: Edit = []): string => (typeof edit === "function" ? edit(text) : `${text}${edit.map((l) => `${l}\n`).join("")}`);

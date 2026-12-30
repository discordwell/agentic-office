// A small file of each kind that ao works on, with the same words in it, and the files of its folder read and typed
// otherwise as an agent's file tools would.
import { existsSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { deck, bullets, title } from "../../../calls/src/testing/decks.ts";
import { each } from "../../../calls/src/testing/each.ts";
import { pdf } from "../../../calls/src/testing/pdf.ts";
import { made } from "../../../calls/src/testing/sheets.ts";
import { file, p } from "../../../calls/src/testing/word-folder.ts";
import { runAo } from "../cli.ts";
import { written } from "./files.ts";

/** What each of the files says of a slip. */
export const LET = "Skelby Sailing 12";
export const EACH_KIND = ["a Word file", "a workbook", "a deck", "a PDF"] as const;
export type Kind = (typeof EACH_KIND)[number];
export const KINDS: Readonly<Record<Kind, { readonly name: string; readonly bytes: Uint8Array }>> = {
  "a Word file": { name: "Slips.docx", bytes: file(p(LET), p("Slips are let by the month.")) },
  "a workbook": { name: "Slips.xlsx", bytes: made({ Slips: [["Slip", "Let to"], ["A1", LET]] }) },
  "a deck": { name: "Slips.pptx", bytes: deck([{ id: 256, shapes: title("Slips") + bullets(LET, "Slips are let by the month.") }]) },
  "a PDF": { name: "Slips.pdf", bytes: pdf([[[LET, 72, 700], ["Slips are let by the month, and the board keeps the book of them.", 72, 660]]]) },
};
/** One rule on a file of each kind: every kind that breaks it is told by name. */
export const onEachKind = (holds: (kind: Kind) => Promise<void>): Promise<void> => each(EACH_KIND.map((kind) => [kind] as const), holds);

/** The command in this process, with no program to draw pages. */
export const ao = (...args: string[]): ReturnType<typeof runAo> => runAo(args, { PATH: "" });
export const put = (kind: Kind): string => written(KINDS[kind].name, KINDS[kind].bytes);
export const bytesAt = (path: string): Uint8Array => new Uint8Array(readFileSync(path));
export const folderOf = (path: string): string => `${path}.ao`;
/** The paths of a folder's files that are for reading, its own state left out. */
export const filesIn = (path: string): string[] =>
  existsSync(folderOf(path))
    ? readdirSync(folderOf(path), { recursive: true, withFileTypes: true }).filter((e) => e.isFile() && !e.parentPath.includes(".state") && !e.name.startsWith(".")).map((e) => join(e.parentPath, e.name)).sort()
    : [];
/** All that a folder says, file after file. */
export const folderText = (path: string): string => filesIn(path).map((f) => readFileSync(f, "utf8")).join("\n");
/** Words typed for others wherever the folder's files hold them. */
export function typed(path: string, was: string, now: string): void {
  let some = false;
  for (const f of filesIn(path)) {
    const text = readFileSync(f, "utf8");
    if (!text.includes(was)) continue;
    some = true;
    writeFileSync(f, text.replaceAll(was, now));
  }
  if (!some) throw new Error(`no file of ${basename(path)}.ao holds ${was}`);
}

// A Word file's folder in memory, as `ao open` lays it out: lines of it typed otherwise, and the save of them, with what
// the save says of each and the lines it did not write.
import type { FolderNote, FolderProblem, SaveReport } from "@agentic-office/contracts/folder";
import { aoReceipt, headerLinesPlaced } from "@agentic-office/service/ao";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
import { folderFile } from "@agentic-office/service/folder";
import type { CallId } from "@agentic-office/types";
import { openedFile } from "../file.ts";
import { openSession, type Session } from "../session.ts";
import { NOW } from "./calls.ts";
import { edited, para, partOf, run, word } from "./word.ts";

type Typed = ((lines: string[]) => readonly string[]) | string;
export interface SaveAs {
  readonly tracked?: boolean;
  readonly author?: string;
}

async function sessionOn(bytes: Uint8Array, { tracked = false, author = "Ann Teal" }: SaveAs): Promise<Session> {
  const file = await openedFile(bytes);
  if (!file.ok) throw new Error(file.refused.said);
  const s = await openSession(file.file, { author, tracked, now: NOW, onlyAsked: false });
  // A file written stands beside those that were not, as on a disk.
  const put = s.store.write.bind(s.store);
  s.store.write = (doc, files) => {
    const of = new Set(files.map((f) => f.path));
    s.store.over = new Map([...s.store.over].filter(([path]) => !of.has(path)));
    return put(doc, [...s.store.files().filter((f) => !of.has(f.path)), ...files]);
  };
  return s;
}

/** A line without the names of its paragraphs. */
export const bare = (line: string): string => line.replace(/\{[0-9a-z]{6}\} ?/gu, "").trimEnd();
const linesOf = (text: string): string[] => text.trimEnd().split("\n").filter((l) => l !== "");

/** The folder's files of a Word file, as they stand on opening it. */
export async function laidOut(bytes: Uint8Array, as: SaveAs = {}): Promise<ReadonlyMap<string, string>> {
  const s = await sessionOn(bytes, as);
  return new Map(s.store.files().map((f) => [f.path, f.text]));
}
/** The lines of the text, or of another file of the folder, without names; the last section's line is left out. */
export async function lines(bytes: Uint8Array, path = "body.md"): Promise<string[]> {
  const text = (await laidOut(bytes)).get(path) ?? "";
  return linesOf(text).map(bare).filter((l) => !l.endsWith("⟦end of the document⟧"));
}

/** The parts of a file by name, with their bytes. */
function partsOf(file: Uint8Array): Map<string, string> {
  const r = openPackage(file, DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  return new Map(packageParts(r.doc).map(({ name }) => {
    const read = partBytes(r.doc, name);
    return [name, read?.ok === true ? Buffer.from(read.bytes).toString("base64") : ""];
  }));
}
/** The parts that two files have otherwise, or that one of them lacks. */
export function differing(a: Uint8Array, b: Uint8Array): string[] {
  const [x, y] = [partsOf(a), partsOf(b)];
  return [...new Set([...x.keys(), ...y.keys()])].filter((p) => x.get(p) !== y.get(p)).sort();
}

export interface WordSaved {
  readonly file: Uint8Array;
  readonly outcome: SaveReport["outcome"];
  readonly report: SaveReport;
  /** The lines of the text of the saved file. */
  readonly lines: readonly string[];
  /** What the save did beside what was typed, or read otherwise, each by its kind; the core's own among them. */
  readonly notes: readonly string[];
  readonly noted: readonly FolderNote[];
  /** The lines not written, each with why. */
  readonly problems: readonly FolderProblem[];
  /** What a person is told of the save. */
  readonly told: string;
  /** A part of the saved file, the text's where none is named. */
  xml(part?: string): string;
  /** The lines of a file of the folder as the save left them, those it did not write among them. */
  left(path?: string): readonly string[];
  /** The folder's files as they were laid out before it, and as it left them. */
  readonly folder: { readonly before: ReadonlyMap<string, string>; readonly after: ReadonlyMap<string, string> };
  /** That folder typed in again, and saved. */
  again(typed: TypedIn): Promise<WordSaved>;
}
type TypedIn = Typed | Readonly<Record<string, Typed>>;

/** The folder saved with files typed anew, each made of the lines it has: the text alone, or files by their paths. */
export const saved = async (bytes: Uint8Array, typed: TypedIn, as: SaveAs = {}): Promise<WordSaved> => step(await sessionOn(bytes, as), typed, as);

/** A save of what is typed over the folder's files, or over `left`, the files as a save before it left them. */
async function step(s: Session, typed: TypedIn, as: SaveAs, left: ReadonlyMap<string, string> = new Map()): Promise<WordSaved> {
  const base = new Map(s.store.files().map((f) => [f.path, f.text]));
  const by = typeof typed === "function" || typeof typed === "string" ? { "body.md": typed } : typed;
  const over = new Map(left);
  for (const [path, to] of Object.entries(by)) over.set(path, typeof to === "string" ? to : `${to((left.get(path) ?? base.get(path) ?? "").trimEnd().split("\n")).join("\n")}\n`);
  const typedNew = [...over].flatMap(([path, text]) => (base.has(path) ? [] : [folderFile(path, text, "it is not part of the document")]));
  await s.store.write(s.file, typedNew);
  s.store.over = new Map([...over, ...headerLinesPlaced(base, over)]);
  await s.folder.save({ outcome: "edited" }, "save-1" as CallId);
  const report = s.folder.reports().at(-1);
  if (report === undefined) throw new Error("the save gave no report");
  await s.doc.closeTurn("end_of_turn");
  const after = new Map((await s.store.read()).map((f) => [f.path, f.text]));
  const file = s.bytes();
  const noted = report.outcome === "refused" ? [] : report.notes;
  const looks = report.outcome === "refused" ? [] : (report.looks ?? []);
  return {
    file,
    outcome: report.outcome,
    report,
    lines: await lines(file),
    notes: [...noted, ...looks].map((n) => n.note),
    noted,
    problems: report.outcome === "applied" ? [] : report.problems,
    told: aoReceipt("file.docx", report, () => null),
    xml: (part) => partOf(file, part),
    left: (path = "body.md") => linesOf(after.get(path) ?? "").map(bare),
    folder: { before: base, after },
    again: async (more) => {
      const next = await sessionOn(file, as);
      return step(next, more, as, await renamed(after, s, next));
    },
  };
}

/** The folder a save left, its lines named as another session of the same file names them. */
async function renamed(left: ReadonlyMap<string, string>, was: Session, now: Session): Promise<ReadonlyMap<string, string>> {
  const at = new Map((await now.anchors()).entries.map((e) => [JSON.stringify([e.scope, e.path]), e.anchor]));
  const names = new Map((await was.anchors()).entries.map((e) => [e.anchor as string, at.get(JSON.stringify([e.scope, e.path]))]));
  return new Map([...left].map(([path, text]) => [path, text.replace(/(?<=\{)\w{6}(?=\})/gu, (a) => names.get(a) ?? a)]));
}

/** `added` put after the line that holds `after`. */
export const under =
  (after: string, ...added: readonly string[]) =>
  (all: string[]): string[] => {
    const at = all.findIndex((l) => l.includes(after));
    if (at < 0) throw new Error(`no line holds ${after}`);
    return all.toSpliced(at + 1, 0, ...added);
  };
/** `was` written as `now` wherever it stands. */
export const written =
  (...pairs: readonly (readonly [was: string | RegExp, now: string])[]) =>
  (all: string[]): string[] =>
    all.map((l) => pairs.reduce((t, [was, now]) => t.replace(was, now), l));

/** A level of a list: its number's format, its text and its indent. */
type Level = readonly [format: string, text: string, left?: number];
/** The file with more lists, by their w:numId, each of its levels. */
export const listed = (file: Uint8Array, lists: Readonly<Record<number, readonly Level[]>>): Uint8Array =>
  edited(file, "/word/numbering.xml", (xml) => {
    const level = ([format, text, left]: Level, k: number): string =>
      `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left ?? 720 * (k + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
    const all = Object.entries(lists);
    const made = all.map(([id, levels]) => `<w:abstractNum w:abstractNumId="${id}0"><w:multiLevelType w:val="multilevel"/>${levels.map(level).join("")}</w:abstractNum>`);
    const nums = all.map(([id]) => `<w:num w:numId="${id}"><w:abstractNumId w:val="${id}0"/></w:num>`);
    const at = xml.indexOf("<w:num ") < 0 ? xml.lastIndexOf("</w:numbering>") : xml.indexOf("<w:num ");
    return `${xml.slice(0, at)}${made.join("")}${xml.slice(at)}`.replace("</w:numbering>", `${nums.join("")}</w:numbering>`);
  });
/** The properties of an item of a list, at a level from 0. */
export const itemOf = (list: number, level = 0): string => `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${list}"/></w:numPr>`;

/** A cell with one paragraph of these words: `tc` its own properties, `props` its paragraph's, `look` its words'. */
export const cell = (text: string, { tc = "", props = "", look = "" }: { readonly tc?: string; readonly props?: string; readonly look?: string } = {}): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${tc}</w:tcPr>${para(text === "" ? "" : `<w:r>${look === "" ? "" : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`, { props })}</w:tc>`;
/** A table of rows made of such cells, as many columns of 150 pt as its first row has: `pr` its properties, each row's own before its cells. */
export const grid = (pr: string, ...rows: readonly string[]): string =>
  `<w:tbl><w:tblPr>${pr}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat((rows[0] ?? "").split("<w:tc>").length - 1)}</w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join("")}</w:tbl>`;
/** A file of these blocks. */
export const file = (...blocks: readonly string[]): Uint8Array => word(blocks.join(""));
/** A paragraph of these words with these properties. */
export const p = (text: string, props = ""): string => para(run(text), { props });

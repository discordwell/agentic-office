// ao new <file.docx> --from <a.docx> <b.docx>... [--like <house.docx>]: Word files joined into one, in the order given
// (core/join), each as it looks or all in the look of one more, then laid out as ao open lays out any file. The sources
// are read, never changed.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { basename } from "node:path";
import { DEFAULT_LIMITS, docxLike, joinDocuments, openPackage, type JoinFile } from "@agentic-office/service/core";
import { pathsOf } from "@agentic-office/host/state";
import { joinedLines } from "./joined-receipt.ts";
import { makeLine, oldFile } from "./old-forms.ts";
import { aoOpen, type Asked, type Said } from "./verbs.ts";

/** A Word file of today's form, one with macros and a template too, whose words a join takes. */
export const isWordFile = (path: string): boolean => /\.do[ct][xm]$/iu.test(path);

/** A source read, or why it cannot be joined and what to give instead. */
function sourceOf(path: string): JoinFile | string {
  const name = basename(path);
  if (!existsSync(path)) return `no file ${path}`;
  const old = oldFile(path);
  if (old !== null) return `${name} is ${old.what}: make a Word file of it first, ${makeLine(path, old)}, and join that`;
  if (/\.pdf$/iu.test(path)) return `${name} is a PDF: make a Word file of it first, ${makeLine(path, { to: ".docx" })}, and join that`;
  if (!isWordFile(path)) return `${name} is not a Word file (.docx)`;
  const opened = openPackage(new Uint8Array(readFileSync(path)), DEFAULT_LIMITS);
  if (opened.ok) return { name, doc: opened.doc };
  return opened.refusal.reason === "encrypted"
    ? `${name} opens with a password, which ao does not take off: give a copy of it saved without one`
    : `${name} cannot be read as a Word file (${opened.refusal.detail})`;
}

/** The file whose look the joined one takes, emptied of its own words, headers and footers, or why it cannot give it. */
function lookOf(path: string): JoinFile | string {
  const source = sourceOf(path);
  if (typeof source === "string") return source;
  const made = docxLike(new Uint8Array(readFileSync(path)), true);
  if (typeof made === "string") return `${source.name} cannot be read as a Word file (${made})`;
  const opened = openPackage(made.bytes, DEFAULT_LIMITS);
  return opened.ok ? { name: source.name, doc: opened.doc } : `${source.name} cannot be read as a Word file (${opened.refusal.detail})`;
}

/** Why none of it was made, a line for each file that stands in the way. */
const refused = (why: readonly string[]): Said => ({
  exit: 2,
  text: why.length === 1 ? `ao: ${why[0]}. Nothing was made.` : ["ao: nothing was made:", ...why.map((w) => `- ${w}`)].join("\n"),
});

export async function newJoined(file: string, from: readonly string[], like: string | null, asked: Asked): Promise<Said> {
  if (existsSync(file)) return { exit: 2, text: `ao: ${file} is there already: ao open opens it` };
  const reads = from.map(sourceOf);
  const look = like === null ? null : lookOf(like);
  const why = [...reads, look].filter((r) => typeof r === "string");
  if (why.length > 0 || typeof look === "string") return refused(why);
  const files = reads.filter((r) => typeof r !== "string");
  const made = joinDocuments(files, look);
  if (!made.ok) return refused(made.why.map((w) => (w.file === null ? `the files cannot be joined: ${w.detail}` : `${w.file} ${w.detail}`)));
  writeFileSync(file, made.bytes, { flag: "wx" });
  const opened = await aoOpen(file, asked);
  if (opened.exit !== 0) return opened;
  const names = files.map((f) => f.name);
  const said = joinedLines(pathsOf(file).folder, { name: basename(file), from: names, sections: made.sections, behind: made.behind, look: look === null ? null : { name: look.name, others: made.styles } });
  return { exit: 0, text: [...said, "", opened.text].join("\n") };
}

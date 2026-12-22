// ao new <file.docx> --from <a.docx> <b.docx>...: Word files joined into one, in the order given (core/join), then
// laid out as ao open lays out any file. The sources are read, never changed.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { basename } from "node:path";
import { DEFAULT_LIMITS, joinDocuments, openPackage, type JoinFile } from "@agentic-office/service/core";
import { pathsOf } from "@agentic-office/host/state";
import { joinedLines } from "./joined-receipt.ts";
import { makeLine, oldFile } from "./old-forms.ts";
import { aoOpen, type Asked, type Said } from "./verbs.ts";

/** A source read, or why it cannot be joined and what to give instead. */
function sourceOf(path: string): JoinFile | string {
  const name = basename(path);
  if (!existsSync(path)) return `no file ${path}`;
  const old = oldFile(path);
  if (old !== null) return `${name} is ${old.what}: make a Word file of it first, ${makeLine(path, old)}, and join that`;
  if (/\.pdf$/iu.test(path)) return `${name} is a PDF: make a Word file of it first, ${makeLine(path, { to: ".docx" })}, and join that`;
  if (!/\.docx$/iu.test(path)) return `${name} is not a Word file (.docx)`;
  const opened = openPackage(new Uint8Array(readFileSync(path)), DEFAULT_LIMITS);
  if (opened.ok) return { name, doc: opened.doc };
  return opened.refusal.reason === "encrypted"
    ? `${name} opens with a password, which ao does not take off: give a copy of it saved without one`
    : `${name} cannot be read as a Word file (${opened.refusal.detail})`;
}

/** Why none of it was made, a line for each file that stands in the way. */
const refused = (why: readonly string[]): Said => ({
  exit: 2,
  text: why.length === 1 ? `ao: ${why[0]}. Nothing was made.` : ["ao: nothing was made:", ...why.map((w) => `- ${w}`)].join("\n"),
});

export async function newJoined(file: string, from: readonly string[], asked: Asked): Promise<Said> {
  if (existsSync(file)) return { exit: 2, text: `ao: ${file} is there already: ao open opens it` };
  const reads = from.map(sourceOf);
  const why = reads.filter((r) => typeof r === "string");
  if (why.length > 0) return refused(why);
  const files = reads.filter((r) => typeof r !== "string");
  const made = joinDocuments(files);
  if (!made.ok) return refused([`${made.file ?? "the files"} cannot be joined: ${made.detail}`]);
  writeFileSync(file, made.bytes, { flag: "wx" });
  const opened = await aoOpen(file, asked);
  if (opened.exit !== 0) return opened;
  const said = joinedLines(pathsOf(file).folder, basename(file), files.map((f) => f.name), made.sections);
  return { exit: 0, text: [...said, "", opened.text].join("\n") };
}

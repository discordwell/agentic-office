// ao new <file.docx> --from <old.doc>, <file.xlsx> --from <old.xls>, <file.pptx> --from <old.ppt>: a file of today's form made from one of an older or a neighbouring form by
// LibreOffice, in a profile of its own that runs no macro and reaches no server. LibreOffice's word that it converted
// the file is no proof, so ao counts what stands in both by readers of its own and names what the new file lacks. The
// old file is read, never written.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { basename, extname } from "node:path";
import { formOf, oldHeld, writtenBy, type Compared, type OldHeld } from "@agentic-office/service/ao/from-old";
import { DEFAULT_LIMITS, openPackage, packageKind } from "@agentic-office/service/core";
import { ooxmlConverter, ooxmlWhenFree } from "@agentic-office/service/render";
import { aoHost } from "@agentic-office/host/host";
import { deckOpen } from "./deck/verbs.ts";
import { limitOf, type Limit } from "./limit.ts";
import { MADE, makeLine, oldFile, type OldFile } from "./old-forms.ts";
import { aoOpen, type Asked, type Said } from "./verbs.ts";
import { xlsxOpen } from "./xlsx/verbs.ts";

const refused = (text: string): Said => ({ exit: 2, text: `ao: ${text}` });
/** What each ending of today is to the converter, to the package reader and to the command that opens it. */
const MAKES = {
  ".docx": { format: "docx", kind: "wordprocessing", open: (file: string, asked: Asked) => aoOpen(file, asked) },
  ".xlsx": {
    format: "xlsx",
    kind: "spreadsheet",
    open: (file: string, asked: Asked, env: NodeJS.ProcessEnv) => xlsxOpen(file, asked.author, false, env),
  },
  ".pptx": {
    format: "pptx",
    kind: "presentation",
    open: (file: string, asked: Asked, env: NodeJS.ProcessEnv) => deckOpen(file, asked.author, false, env),
  },
} as const;

/** Why `file` cannot be made from `from`, or the old file it is made from. */
function sourceOf(file: string, from: readonly string[], like: string | null): string | { readonly path: string; readonly old: OldFile } {
  const path = from.find((f) => oldFile(f) !== null) ?? "";
  const old = oldFile(path);
  if (old === null) return `no file ${path}`;
  const name = basename(path);
  if (from.length > 1) return `${name} makes ${MADE[old.to]} of its own: give it alone, ${makeLine(path, old)}`;
  if (like !== null) return `--from and --like do not go together: the file made from ${name} takes the look ${name} has`;
  if (extname(file).toLowerCase() !== old.to)
    return `${name} is ${old.what}, and ao makes ${MADE[old.to]} (${old.to}) from it: ${makeLine(path, old)}`;
  if (existsSync(file)) return `${file} is there already: ao open opens it`;
  return existsSync(path) ? { path, old } : `no file ${path}`;
}

/** The new file's bytes and the program that made them, or why there are none. */
type Converted = { readonly bytes: Uint8Array; readonly by: string } | { readonly why: string };

async function converted(path: string, old: OldFile, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): Promise<Converted> {
  const name = basename(path);
  const transport = aoHost().converter(env, limit);
  const save = `open ${name} in ${old.program}, save it as ${old.to} and give ao that file`;
  if (transport === null)
    return { why: `making ${MADE[old.to]} from ${name} needs LibreOffice (soffice), which is not installed here. Nothing was made. Install LibreOffice, or ${save}.` };
  const r = await ooxmlWhenFree(ooxmlConverter(transport), { bytes, name }, MAKES[old.to].format, limit.left());
  if (!r.ok) {
    const why = r.refusal.code === "deadline" ? `did not convert ${name} within ao's ${limit.seconds} s` : `could not read ${name}: it may be damaged, or no such file`;
    return { why: `LibreOffice ${why}. Nothing was made. To go on, ${save}.` };
  }
  const by = writtenBy(r.bytes, MAKES[old.to].kind);
  return by === null ? { why: `LibreOffice wrote ${name} so that ao cannot open it. Nothing was made. To go on, ${save}.` } : { bytes: r.bytes, by };
}

/** What stands in both files, what does not, and what was not compared. */
function comparedLines(name: string, file: string, held: OldHeld, made: Uint8Array): { readonly whole: boolean; readonly lines: string[] } {
  const c: Compared | null = held.kind === "read" ? held.against(made) : null;
  if (c === null) {
    const why = held.kind === "unread" ? held.why : "the new file does not open";
    return { whole: true, lines: [`Not counted: ao does not read ${name} itself (${why}), so it cannot say what is missing. Compare the pages ao look "${file}" draws with the old file's.`] };
  }
  return {
    whole: c.apart.length === 0,
    lines: [
      ...(c.apart.length === 0 ? [] : [`Not the same in ${basename(file)}:`, ...c.apart.map((l) => `- ${l}`)]),
      ...(c.same.length === 0 ? [] : [`Counted in both files and the same: ${c.same.join(", ")}.`]),
      ...c.left,
      `Not compared: ${c.unseen}. ao look "${file}" draws its pages.`,
    ],
  };
}

export async function newFromOld(file: string, from: readonly string[], like: string | null, asked: Asked, env: NodeJS.ProcessEnv): Promise<Said> {
  const source = sourceOf(file, from, like);
  if (typeof source === "string") return refused(source);
  const { path, old } = source;
  const [name, bytes] = [basename(path), new Uint8Array(readFileSync(path))];
  const form = formOf(bytes);
  const held = oldHeld(form, bytes);
  if (form === "locked" || held.kind === "locked")
    return refused(`${name} opens only with a password, and ao opens no such file. Nothing was made. Open it in ${old.program}, save a copy without the password, and give ao that copy.`);
  if (form === "other")
    return refused(`${name} is not ${old.what}, though its name says so: it is damaged, or another program's file. Nothing was made.`);
  const today = form === "office" ? openPackage(bytes, DEFAULT_LIMITS, [MAKES[old.to].kind]) : null;
  if (today?.ok === true && packageKind(today.doc) === MAKES[old.to].kind) {
    writeFileSync(file, bytes, { flag: "wx" });
    const opened = await MAKES[old.to].open(file, asked, env);
    return { exit: opened.exit, text: `Made ${basename(file)}: ${name} is a ${old.to} file under an old name, so the new file is the same, byte for byte.\n${opened.text}` };
  }
  const made = await converted(path, old, bytes, env, limitOf(env));
  if ("why" in made) return refused(made.why);
  writeFileSync(file, made.bytes, { flag: "wx" });
  const compared = comparedLines(name, file, held, made.bytes);
  const opened = await MAKES[old.to].open(file, asked, env);
  return {
    exit: opened.exit === 0 && !compared.whole ? 1 : opened.exit,
    text: [`Made ${basename(file)} from ${name} with ${made.by}. ${name} is as it was.`, ...compared.lines, "", opened.text].join("\n"),
  };
}

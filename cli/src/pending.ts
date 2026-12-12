// ao pending: the documents under a folder whose work is not finished, so a turn does not end on them: one an ao
// command saves now (its mark, ended.ts, names a live process), and one whose folder holds edits no save took. The
// plugin's Stop hook (plugin/hooks/stop.sh) asks it before a turn ends. Folders are found by walking the folder a few
// levels down, as a document's folder sits beside it.
import { existsSync, readdirSync } from "node:fs";
import { join, relative, resolve } from "node:path";
import { pathsOf, readHost, STATE_DIR, type Paths } from "@agentic-office/host/state";
import { readBase as deckBase, unsavedOf as deckEdits } from "./deck/folder.ts";
import { writingNow } from "./ended.ts";
import { readBase as pdfBase, unsavedOf as pdfEdits } from "./pdf/folder.ts";
import { wordEdits, type Said } from "./verbs.ts";
import { isScratch } from "./working.ts";
import { readBase as xlsxBase, unsavedOf as xlsxEdits } from "./xlsx/folder.ts";

/** How far below the folder a document's folder is looked for, and the most folders read. */
const DEPTH = 4;
const MOST = 5000;
/** The edited files named of a folder: the rest are counted. */
const SHOWN = 5;

/** Each document folder ao laid out under `root`, by its path. */
function foldersUnder(root: string): string[] {
  const out: string[] = [];
  let read = 0;
  const walk = (dir: string, depth: number): void => {
    if (read++ >= MOST) return;
    let entries;
    try {
      entries = readdirSync(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const e of entries) {
      if (!e.isDirectory()) continue;
      const path = join(dir, e.name);
      if (e.name.endsWith(".ao")) {
        if (existsSync(join(path, STATE_DIR, "host.json"))) out.push(path);
      } else if (depth < DEPTH && !e.name.startsWith(".") && e.name !== "node_modules")
        walk(path, depth + 1);
    }
  };
  walk(root, 0);
  return out.sort();
}

/** The folder's files that hold edits no save took, as its format's close names them. */
async function editsOf(p: Paths): Promise<string[]> {
  if (/\.pptx$/iu.test(p.name)) {
    const base = deckBase(p);
    return base === null ? [] : deckEdits(p, base);
  }
  if (/\.pdf$/iu.test(p.name)) {
    const base = pdfBase(p);
    return base === null ? [] : pdfEdits(p, base);
  }
  if (/\.xls[xm]$/iu.test(p.name)) {
    const base = xlsxBase(p);
    return base === null ? [] : xlsxEdits(p, base);
  }
  const host = readHost(p);
  return host === null || !/\.docx$/iu.test(p.name) ? [] : wordEdits(p, host);
}

/** `saving`: name only the saves that run, not edits waiting for one. Exit 1 when a document is named. */
export async function aoPending(dir: string, saving: boolean): Promise<Said> {
  const root = resolve(dir);
  const lines: string[] = [];
  for (const folder of foldersUnder(root)) {
    const p = pathsOf(folder.slice(0, -".ao".length));
    if (!existsSync(p.file)) continue;
    const name = relative(root, p.file);
    const now = writingNow(p.file);
    if (now !== null) {
      lines.push(
        `ao is ${now.call === "undo" ? "undoing a save of" : "saving"} ${name} in process ${now.pid}: wait for that command to end and read its answer before you end the turn.`,
      );
      continue;
    }
    if (saving) continue;
    const edits = (await editsOf(p)).filter((path) => !isScratch(path));
    const more = edits.length > SHOWN ? `, and ${edits.length - SHOWN} more` : "";
    if (edits.length > 0)
      lines.push(
        `${name}.ao/ holds edits no save took (${edits.slice(0, SHOWN).join(", ")}${more}): save them with ao save "${name}" and read its receipt before you end the turn, or say in your reply why they stay unsaved.`,
      );
  }
  return lines.length === 0
    ? {
        exit: 0,
        text: `Nothing pending: no document under ${root} is being saved or holds edits no save took.`,
      }
    : { exit: 1, text: lines.join("\n") };
}

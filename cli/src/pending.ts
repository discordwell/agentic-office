// ao pending: the documents a Claude Code session worked on (sessions.ts) whose work is not finished, so its turn
// does not end on them: one an ao command saves now (its mark's socket answers, ended.ts), one whose folder holds
// edits no save took, and, once, one with something due (hand-over.ts): faults the session's saves left in it, or the
// pages of one it made that nobody looked at. The plugin's Stop hook (plugin/hooks/stop.sh) asks it, with the
// session's id, before a turn ends. Another session's documents, and documents only ao run by hand touched, hold
// nothing.
import { existsSync } from "node:fs";
import { isAbsolute, relative } from "node:path";
import { pathsOf, readHost, type Paths } from "@agentic-office/host/state";
import { readBase as deckBase, unsavedOf as deckEdits } from "./deck/on-disk.ts";
import { writingNow } from "./ended.ts";
import { handedOver, letGo } from "./hand-over.ts";
import { readBase as pdfBase, unsavedOf as pdfEdits } from "./pdf/folder.ts";
import { sessionFiles } from "./sessions.ts";
import { drawLimit, noteRead } from "./unseen.ts";
import { wordEdits, type Said } from "./verbs.ts";
import { isScratch } from "./working.ts";
import { readBase as xlsxBase, unsavedOf as xlsxEdits } from "./xlsx/folder.ts";

/** The edited files named of a folder: the rest are counted. */
const SHOWN = 5;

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

/** A file as the session reads it: from the folder it works in when the file is under it. */
function nameOf(file: string): string {
  const rel = relative(process.cwd(), file);
  return rel.startsWith("..") || isAbsolute(rel) ? file : rel;
}

const STOP = {
  first: "",
  end: (one: boolean): string =>
    one ? "say in your reply why it stays: it is not listed again" : "say in your reply why one stays: they are not listed again",
  shown: ": they are not shown again.",
};
/** A turn held once has its reply written already, and a run that prints its last reply alone prints the next one. */
const WHOLE_REPLY = "Your next reply may be the only one the person reads: say in it all that changed and what stays.";

/** What a session's documents are asked for: the saves that run alone, or all that is due. */
export type Asked = "saving" | "due";

/**
 * `session`: the Claude Code session asked about, null for none. "saving": name only the saves that run, as a stop does
 * that a hook held before: what still stands then counts as handed over, so no later turn is held for it. Exit 1 when
 * a document is named.
 */
export async function aoPending(session: string | null, asked: Asked, env: NodeJS.ProcessEnv): Promise<Said> {
  if (session === null)
    return {
      exit: 0,
      text: "Nothing pending: ao pending names the documents of a Claude Code session (--session, else CLAUDE_CODE_SESSION_ID), and this command has none.",
    };
  const lines: string[] = [];
  const at = { env, limit: drawLimit(env) };
  let due = false;
  for (const file of sessionFiles(session, env)) {
    const p = pathsOf(file);
    if (!existsSync(p.file) || !existsSync(p.folder)) continue;
    const name = nameOf(p.file);
    const now = await writingNow(p.file);
    if (now !== null) {
      lines.push(
        `ao is ${now.call === "undo" ? "undoing a save of" : "saving"} ${name} in process ${now.pid}: wait for that command to end and read its answer before you end the turn.`,
      );
      continue;
    }
    if (asked === "saving") {
      letGo(p, session);
      continue;
    }
    noteRead(p);
    const edits = (await editsOf(p)).filter((path) => !isScratch(path));
    const more = edits.length > SHOWN ? `, and ${edits.length - SHOWN} more` : "";
    if (edits.length > 0)
      lines.push(
        `${name}.ao/ holds edits no save took (${edits.slice(0, SHOWN).join(", ")}${more}): save them with ao save "${name}" and read its receipt before you end the turn, or say in your reply why they stay unsaved.`,
      );
    const left = await handedOver(p, name, session, { ...STOP, edited: edits.length > 0 }, at);
    due ||= left.lines.length > 0;
    lines.push(...left.lines);
  }
  if (due) lines.push(WHOLE_REPLY);
  return lines.length === 0
    ? {
        exit: 0,
        text: "Nothing pending: no document of this session is being saved, holds edits no save took or has a fault to hand over.",
      }
    : { exit: 1, text: lines.join("\n") };
}

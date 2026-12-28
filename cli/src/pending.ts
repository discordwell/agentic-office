// ao pending: the documents a Claude Code session worked on (sessions.ts) whose work is not finished, so its turn
// does not end on them: one an ao command saves now (its mark's socket answers, ended.ts), one whose folder holds
// edits no save took, and, once, one with something due (hand-over.ts): faults the session's saves left in it, or the
// pages of one it made that nobody looked at. The plugin's Stop hook (plugin/hooks/stop.sh) asks it, with the
// session's id, before a turn ends. Another session's documents, and documents only ao run by hand touched, hold
// nothing. The hook asks with --check, its own input on
// standard input: then what ao check finds in the documents the request changed without ao is named too, once. With
// --again it asks for that a second time, of a turn that wrote a document after it was held: what is new there. With
// --rest it looks, for the same hook, at what a turn left to be looked at once it was over (check/after-turn.ts).
import { existsSync, writeFileSync } from "node:fs";
import { isAbsolute, join, relative } from "node:path";
import { pathsOf, readHost, type Paths } from "@agentic-office/host/state";
import { z } from "zod";
import { lookAfter } from "./check/after-turn.ts";
import { copiesDue, leftDue, untrueDue } from "./check/copies.ts";
import { copiesOf } from "./check/copy-of.ts";
import { changedMeanwhile } from "./check/meanwhile.ts";
import { changedSince, lostSince } from "./check/since-turn.ts";
import { behindLine, behindSince, printsBehind } from "./check/print-behind.ts";
import { modelIn, TurnEnd } from "./check/turn-end.ts";
import { unmarked } from "./check/unmarked.ts";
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
/** How a turn goes on that the plugin's Stop hook held (plugin/hooks/stop.sh says the same where ao is not there). */
const DECIDE = "Mend what is wrong, and leave what was meant or what the person changed: you decide.";
export const WHOLE =
  "The person sees only your next answer, not this and not your last one: give that last answer again, whole and in its order, changed only where the files now differ from it, and open it as you opened that one, with no word of this check or of a repeat. What you leave, tell them there as a fact about the file.";
/** A turn held once has its reply written already, and a run that prints its last reply alone prints the next one. */
const WHOLE_REPLY = "Your next reply may be the only one the person reads: say in it all that changed and what stays.";

const TurnSchema = z.object({ last_assistant_message: z.string().optional(), transcript_path: z.string().optional() });
/** The reply the turn would end on, "" where nothing says it, and the turn itself. */
interface Ending {
  readonly reply: string;
  readonly turn: TurnEnd;
  /** Where the session's record lies; null where nothing says it. */
  readonly record: string | null;
}
/** How long the hook's input is waited for: a command run by hand may have nobody on its standard input. */
const INPUT_MS = 500;

/** The end of the turn that the hook's input tells of. `isSecond`: whether the turn was held already. */
async function endingIn(isSecond: boolean): Promise<Ending> {
  const unsaid = { reply: "", turn: new TurnEnd(null, false, null, isSecond), record: null };
  if (process.stdin.isTTY) return unsaid;
  const got: Buffer[] = [];
  const read = (b: Buffer): void => void got.push(b);
  await new Promise<void>((resolve) => {
    const timer = setTimeout(resolve, INPUT_MS);
    process.stdin.on("data", read).once("end", () => {
      clearTimeout(timer);
      resolve();
    });
  });
  process.stdin.off("data", read).pause();
  try {
    const { last_assistant_message: reply = "", transcript_path: record } = TurnSchema.parse(JSON.parse(Buffer.concat(got).toString("utf8")));
    return { reply, turn: new TurnEnd(record === undefined ? null : modelIn(record), false, record ?? null, isSecond), record: record ?? null };
  } catch {
    return unsaid;
  }
}

/** What a session's documents are asked for: the saves that run alone, all that is due, that and ao check's findings,
 *  the saves that run and those findings in what a turn wrote since it was held, what the last turn left to be looked at
 *  after it, or what the person changed in them since. */
export type Asked = "saving" | "due" | "check" | "again" | "rest" | "changed";

/**
 * `session`: the Claude Code session asked about, null for none. "saving": name only the saves that run, as a stop does
 * that a hook held before: what still stands then counts as handed over, so no later turn is held for it. Exit 1 when
 * a document is named.
 */
export async function aoPending(
  session: string | null,
  asked: Asked,
  env: NodeJS.ProcessEnv,
): Promise<Said> {
  const start = performance.now();
  if (session === null)
    return {
      exit: 0,
      text: "Nothing pending: ao pending names the documents of a Claude Code session (--session, else CLAUDE_CODE_SESSION_ID), and this command has none.",
    };
  if (asked === "changed") return { exit: 0, text: await changedSince(session, nameOf, env, start) };
  if (asked === "rest") {
    await lookAfter(session, nameOf, env, start);
    return { exit: 0, text: "" };
  }
  const lines: string[] = [];
  const again = asked === "again";
  const ending = asked === "check" || again ? await endingIn(again) : null;
  const reply = ending?.reply ?? "";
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
    if (asked === "saving" || again) {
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
    const left = await handedOver(p, name, session, { ...STOP, edited: edits.length > 0, reply, ...(ending === null ? {} : { turn: ending.turn }) }, at);
    due ||= left.lines.length > 0;
    lines.push(...left.lines);
  }
  if (ending !== null) {
    const lost = await lostSince(session, reply, ending.record, ending.turn.forAll, nameOf, env, start);
    if (lines.length > 0 || lost.said.length > 0) ending.turn.hold();
    const [meanwhile, copies, behind] = await Promise.all([
      again ? { said: [], later: [] } : changedMeanwhile(session, ending.record, nameOf, env, start).catch(() => ({ said: [], later: [] })),
      copiesDue(session, reply, nameOf, env, start, ending.turn, lost.places),
      again ? [] : printsBehind(session, reply, env).catch(() => []),
    ]);
    const changed = [...lost.said, ...meanwhile.said, ...copies];
    // The PDF of a document is a matter of its own: a stronger model's turn that nothing else holds ends on it.
    if (ending.turn.forAll || lines.length > 0 || changed.length > 0) changed.push(...behind.map((b) => behindLine(nameOf(b.pdf), nameOf(b.file))));
    else for (const { pdf, file } of behind) ending.turn.wait(pdf, [behindSince(nameOf(pdf), nameOf(file))]);
    if (!again) lines.push(...untrueDue(session, reply, ending.record, nameOf, env));
    const isHeld = lines.length > 0 || changed.length > 0;
    const left = !again && (isHeld || ending.turn.forAll) ? leftDue(session, reply, nameOf, env, isHeld) : [];
    // A turn that goes on may write such a document again: it is told now of what the person changed in it.
    for (const { file, lines: told, now } of [...lost.changed, ...meanwhile.later]) {
      if (now !== undefined && (isHeld || left.length > 0)) changed.push(...now);
      else ending.turn.wait(file, told);
    }
    if (changed.length > 0) lines.push(...changed, DECIDE);
    lines.push(...left);
    // Of a stronger model's answer nothing is said: it seldom takes such a request for a question.
    const dir = copiesOf(session, env);
    if (!again && ending.turn.forAll && lines.length === 0 && dir !== null) lines.push(...unmarked(dir, reply));
    ending.turn.leave(session, nameOf, env);
    // One that is held for all that is found is looked at once more where it then writes a document (plugin/hooks/stop.sh).
    if (!again && ending.turn.forAll && lines.length > 0 && dir !== null) writeFileSync(join(dir, "held"), "");
  }
  if (ending !== null && lines.length > 0) lines.push(WHOLE);
  else if (due) lines.push(WHOLE_REPLY);
  return lines.length === 0
    ? {
        exit: 0,
        text: "Nothing pending: no document of this session is being saved, holds edits no save took or has a fault to hand over.",
      }
    : { exit: 1, text: lines.join("\n") };
}

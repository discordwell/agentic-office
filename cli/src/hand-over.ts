// What is said once of a file before its work is called done, before a turn ends (ao pending, which the plugin's Stop
// hook asks) and before ao close closes: the faults a session's saves left in it, what ao check finds in what
// they made of it (check/due.ts), and the pages of a file it made that nobody looked at (unseen.ts).
// A receipt names a fault in the middle of a long answer two saves ago; here it stands alone, with its place, what a
// person sees and what to write.
import { plural } from "@agentic-office/contracts/view";
import type { Paths } from "@agentic-office/host/state";
import { isTold } from "@agentic-office/service/ao/check";
import { checkDue, noteChecked, NOTHING, type Due } from "./check/due.ts";
import { lessGiven } from "./check/given.ts";
import { findingLines, LATER, type StillFault } from "@agentic-office/service/ao/found";
import type { TurnEnd } from "./check/turn-end.ts";
import { sessionId } from "./sessions.ts";
import { faultsDue } from "./still-faults.ts";
import type { Limit } from "./limit.ts";
import { drawLimit, seen, unseenPages } from "./unseen.ts";
import type { Drawings, Said } from "./verbs.ts";

/** The faults said one by one; past this many the rest are counted. */
const SHOWN = 5;

const NAMED = ["A receipt named it.", "A receipt named both.", "Receipts named them all."] as const;

/** Which of the faults a receipt named before, of `all` that is said. */
function namedText(faults: readonly StillFault[], all: number): string[] {
  const n = faults.filter((f) => f.named).length;
  if (n === 0) return [];
  return n === all ? [NAMED[Math.min(n, 3) - 1] ?? ""] : [`Receipts named ${n} of them.`];
}

/** The heading `receipt` names a fault under, "" for none; null where it does not name it. */
function headingIn(receipt: string, { line }: StillFault): string | null {
  const at = line === undefined ? -1 : receipt.lastIndexOf(line);
  if (at < 0) return null;
  const before = receipt.slice(0, at).split("\n");
  const own = before.pop() ?? "";
  const heading = own.startsWith("- ") ? before.findLast((l) => !l.startsWith("- ")) : own;
  return heading?.split(/[:,(]/u)[0]?.trim() ?? "";
}

/** Faults that stand in full a few lines above: where they are, a line for each heading. */
function aboveText(above: ReadonlyMap<string, readonly StillFault[]>): string[] {
  return [...above].map(([heading, faults]) => {
    const more = faults.length - SHOWN;
    const at = faults.slice(0, SHOWN).map((f) => f.at);
    return `- above${heading === "" ? "" : `, under "${heading}"`}: ${at.join("; ")}${more > 0 ? `; and ${more} more` : ""}`;
  });
}

interface Say {
  /** What stands before the file's name. */
  readonly first: string;
  /** How the work goes on with a fault that stays, after "Mend them and save, or ". */
  readonly end: (one: boolean) => string;
  /** How it goes on with pages that stay as they are, after "Look at each and mend what the person who gets it would send back". */
  readonly shown: string;
  /** The receipt the same answer starts with, whose faults are not said again. */
  readonly receipt?: string;
  /** Whether the folder holds edits no save took: the pages are then not the file's last, and wait. */
  readonly edited?: boolean;
  /** The reply the turn would end on: what it tells the person already is not said. */
  readonly reply?: string;
  /** The turn that would end: what does not hold it is not said here. */
  readonly turn?: TurnEnd;
}

/** The faults due of one file, as lines; none where none is. */
function faultsText(name: string, due: readonly StillFault[], receipt: string): string[] {
  if (due.length === 0) return [];
  const { above = [], full = [] } = Object.groupBy(due, (f) => (headingIn(receipt, f) === null ? "full" : "above"));
  const more = full.length - SHOWN;
  return [
    `${name} still has ${plural(due.length, "fault")} that saves of this work left in it:`,
    ...aboveText(Map.groupBy(above, (f) => headingIn(receipt, f) ?? "")),
    ...full.slice(0, SHOWN).map((f) => `- ${f.at}: ${f.seen}. ${f.fix}.`),
    ...(more > 0 ? [`- and ${more} more`] : []),
  ];
}

/** What a check finds in one file, as lines; none where it finds nothing. `also`: faults stand above. */
function foundText(name: string, { found, old, later }: Due, also: boolean): string[] {
  if (found.length === 0) return [];
  return [
    `${also ? "And" : name} against ${later ? LATER : "the file as this work first opened it"}:`,
    ...findingLines(found, SHOWN),
    ...(old === null ? [] : [`The file as it was is ${old} until ao closes it.`]),
  ];
}

/** What is due of one file but its pages, as lines, and how the work goes on; none where nothing is. */
async function dueText(p: Paths, name: string, session: string | null, { first, end, receipt = "", edited = false, reply = "", turn }: Say, at: At): Promise<string[]> {
  const faults = await lessGiven(faultsDue(p, session).filter((f) => !isTold(f, reply)), [], at.env, at.limit);
  // Edits no save took make another file of it, which its save's hand-over looks at. A check that fails says nothing.
  const check = edited ? NOTHING : await checkDue(p, session, at.env, at.limit).catch(() => NOTHING);
  const known = new Set(faults.map((f) => f.key));
  const due = { ...check, found: check.found.filter((f) => !known.has(f.key) && !isTold(f, reply)) };
  const all = faults.length + due.found.length;
  if (all === 0 || turn?.isHeldFor(p.file, [...faults, ...due.found]) === false) return [];
  const above = faults.some((f) => headingIn(receipt, f) !== null);
  const [start = "", ...rest] = [...faultsText(name, faults, receipt), ...foundText(name, due, faults.length > 0)];
  const last = `Mend ${all === 1 ? "it" : "them"} and save, or ${end(all === 1)}.`;
  return [`${first}${start}`, ...rest, [...(above ? [] : namedText(faults, all)), last].join(" ")];
}

/** What the work of a hand-over runs by. `limit`: the drawings'. */
interface At {
  readonly env: NodeJS.ProcessEnv;
  readonly limit: Limit;
}

/** What is due of one file, as lines, with the drawings they name; no line where nothing is. */
export interface Handed {
  readonly lines: readonly string[];
  readonly drawn: Drawings | null;
}

/** What is due of one file `session` worked on, from now on said. */
export async function handedOver(
  p: Paths,
  name: string,
  session: string | null,
  say: Say,
  at: At,
): Promise<Handed> {
  // A look that fails says nothing of the work: it goes on as where nothing can draw.
  const [faults, pages] = await Promise.all([
    dueText(p, name, session, say, at),
    say.edited === true || say.turn?.forAll === false ? null : unseenPages(p, session, at.env, at.limit).catch(() => null),
  ]);
  if (pages === null) return { lines: faults, drawn: null };
  const { unit, text, drawn } = pages;
  const [first, goesOn] = faults.length === 0 ? [say.first, say.shown] : ["", " too."];
  return {
    lines: [
      ...faults,
      `${first}${name} was made in this work and none of its ${unit} was looked at. This is how they look:`,
      text,
      `Look at each and mend what the person who gets it would send back${goesOn}`,
    ],
    drawn,
  };
}

/** Counts what is due of a file as said, where its turn is let go. */
export function letGo(p: Paths, session: string | null): void {
  faultsDue(p, session);
  noteChecked(p);
  seen(p);
}

/**
 * What a close answers in place of closing, the first time, where something is due of the file; null where nothing is,
 * and the close goes on. `receipt`: that of the save it closes after, in the same answer.
 */
export async function closeHeld(p: Paths, env: NodeJS.ProcessEnv, receipt = ""): Promise<Said | null> {
  const again = `run ao close "${p.name}" again, which closes it as it is`;
  const say = {
    first: "Not closed yet: ",
    receipt,
    end: (one: boolean): string => `${again}, and say in your reply why ${one ? "it" : "one"} stays`,
    shown: `, or ${again}.`,
  };
  const { lines, drawn } = await handedOver(p, p.name, sessionId(env["CLAUDE_CODE_SESSION_ID"]), say, {
    env,
    limit: drawLimit(env),
  });
  return lines.length === 0 ? null : { exit: 1, text: lines.join("\n"), ...(drawn === null ? {} : { drawn }) };
}

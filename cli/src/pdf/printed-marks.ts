// What a save tells its lines to write instead where they asked for print the page has no place for: a printed highlight
// or underline, which is a mark and a printed note after the same words, and a printed note with no room beside its
// words, which goes at a height of its page. The lines named are tried on the saved file all together, as the next
// save writes them: where a margin has no room for them all, the one the engine refuses is given another height, or the
// mark alone. Where the engine does not find a mark's words, that is said first.
import type { RefusalReason } from "@agentic-office/contracts";
import {
  lineNamed,
  newNote,
  printedMarkWhy,
  reasonWords,
  type MarkAdvice,
  type NoteChange,
  type PrintedMark,
  type Problem,
} from "@agentic-office/service/ao/pdf";
import type { Limit } from "../limit.ts";
import type { PdfTurn } from "./engine.ts";
import { engineLine, keyOfNote, type Sent } from "./send.ts";

type Refused = Sent<NoteChange>["refused"][number];
type NoRoom = Extract<RefusalReason, { readonly code: "invalid_input" }>;

/** A line the save did not write and what it is told so far; `mark` is null for a printed note with no room. */
interface Ask {
  readonly mark: PrintedMark | null;
  readonly text: string;
  advice: MarkAdvice;
  /** The engine's last refusal of a line of it for room. */
  room: NoRoom | null;
}

const noRoom = (r: RefusalReason): NoRoom | null =>
  r.code === "invalid_input" && (r.issues[0]?.problem.startsWith("has no room") ?? false) ? r : null;

/** The start of a line that prints a note where its page has room, as the engine's refusal for room names it. */
const spotOf = (r: NoRoom): string | null =>
  /`(printed [^`]*% down:)/u.exec(r.issues[0]?.expected ?? "")?.[1] ?? null;

/** The lines the advice names, as items of the next save, the mark first. */
function itemsOf({ mark, text, advice }: Ask): NoteChange["item"][] {
  if (advice.how === "reworded") return [];
  const spot = advice.how === "alone" && advice.spot !== null ? [`${advice.spot} ${text}`] : [];
  const beside = advice.how === "both" && mark !== null ? [mark.printed] : spot;
  return [...(mark === null ? [] : [mark.mark]), ...beside].flatMap((line) => newNote(line) ?? []);
}

/** Tells `ask` less, or another height, after the engine refused its item `k`; false for a refusal of another kind. */
function toldAgain(ask: Ask, k: number, r: RefusalReason, engine: string): boolean {
  if (ask.mark !== null && k === 0) {
    ask.advice = { how: "reworded", reason: reasonWords(r, (a) => `{${a}}`, engine) };
    return true;
  }
  const room = noRoom(r);
  if (room === null) return false;
  const spot = spotOf(room);
  const same = ask.advice.how === "alone" && ask.advice.spot === spot;
  ask.advice = { how: "alone", spot: same ? null : spot };
  ask.room = room;
  return true;
}

/**
 * Tries what `asks` are told until the engine takes all of it in one write to the file `t` opened, for at most a third
 * of the time the save has left; what no trial reached then stays told as it was.
 */
async function settle(t: PdfTurn, asks: readonly Ask[], limit: Limit): Promise<void> {
  const enough = (limit.left() * 2) / 3;
  const read = await t.s.read({ part: "facts" }, t.call(), t.render);
  if ("outcome" in read) return;
  const draft = read.projection.facts.draft;
  for (let left = 4 * asks.length; left > 0 && limit.left() > enough; left--) {
    const lines = asks.flatMap((ask) => itemsOf(ask).map((item, k) => ({ ask, k, item })));
    if (lines.length === 0) return;
    const items = lines.map((l) => l.item);
    const out = await t.s.trial("pdf.annotate", { base: draft, items }, t.call());
    if (out.outcome === "applied") return;
    const at = lineNamed(out.reason, items.map((item) => keyOfNote({ item, place: null })));
    const hit = at === null ? undefined : lines[at];
    if (hit === undefined || !toldAgain(hit.ask, hit.k, out.reason, engineLine(t, "pdf.annotate", out))) return;
  }
}

/** A printed note refused for room whose refusal names a height of its page; null for any other refused line. */
function askOf({ item: { item }, reason }: Refused): Ask | null {
  const room = noRoom(reason);
  const spot = room === null ? null : spotOf(room);
  return room === null || spot === null || item.note === undefined
    ? null
    : { mark: null, text: item.note, advice: { how: "alone", spot }, room };
}

/**
 * The save's problems and refused notes, each printed mark and each printed note with no room told what the next save
 * takes when all of it is written together. `reopened` is a turn on the file as this save leaves it, since the notes of
 * one turn are placed together and those a save has written stay where they are.
 */
export async function triedAdvice(
  reopened: () => PdfTurn,
  problems: readonly Problem[],
  marks: readonly { readonly line: number; readonly mark: PrintedMark }[],
  notes: Sent<NoteChange>,
  limit: Limit,
): Promise<{ readonly problems: Problem[]; readonly notes: Sent<NoteChange> }> {
  const byLine = new Map(
    marks.map(({ line, mark }): [number, Ask] => [
      line,
      { mark, text: mark.text, advice: { how: "both" }, room: null },
    ]),
  );
  const refused = notes.refused.map((r) => ({ r, ask: askOf(r) }));
  const asks = [...byLine.values(), ...refused.flatMap(({ ask }) => ask ?? [])];
  // One printed note alone was tried by the engine that refused it.
  if (marks.length > 0 || asks.length > 1) {
    const t = reopened();
    await settle(t, asks, limit);
    await t.close();
  }
  return {
    problems: problems.map((p) => {
      const ask = p.file === "notes.md" && p.line !== null ? byLine.get(p.line) : undefined;
      return ask?.mark == null ? p : { ...p, why: printedMarkWhy(ask.mark, ask.advice) };
    }),
    notes: { ...notes, refused: refused.map(({ r, ask }) => (ask === null ? r : { ...r, reason: retold(r, ask) })) },
  };
}

/** A refused printed note's reason with the height it is told to write now: why it had no room stays as it was. */
function retold(r: Refused, ask: Ask): RefusalReason {
  const [was, now] = [noRoom(r.reason)?.issues[0], ask.room?.issues[0]];
  if (was === undefined || now === undefined) return r.reason;
  const none = ask.advice.how === "alone" && ask.advice.spot === null;
  const expected = none ? now.expected.replace(/; or, for a page read on paper.*$/u, "") : now.expected;
  return { code: "invalid_input", issues: [{ ...was, expected }] };
}

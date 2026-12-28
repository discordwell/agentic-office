// joinDeck: what `theirs` did to `base` put onto `now`, with what clashed, what came over, and what somebody who has
// `theirs` open has still to take in.
import { actsTogether, deckSaid, placeAcross, type Act, type Place } from "@agentic-office/service/core/deck-compare";
import { joinDecks, unaccounted, walkedFrom, type Clashed } from "@agentic-office/service/core/deck-join";
import { unknownIds } from "../change-id.ts";
import { newMisfits } from "../deck/fits.ts";
import { openedDeck, type DeckFile } from "../deck/open.ts";
import type { DeckClash, DeckJoined } from "../deck/types.ts";
import { signatureNotes } from "../kept.ts";
import type { JoinOptions, Note, Refusal, Refused, Versions } from "../types.ts";
import { changesOf, differenceOf, movedOf, movedThrough, notesFor, programNotes, type Difference } from "./compare.ts";
import { lineAt, sideIn, type Line } from "./places.ts";

const isWhole = (kind: Clashed["act"]["kind"]): boolean => kind === "added" || kind === "removed";
const partOf = (p: Place | null): DeckClash["part"] => (p === null || p.slide === null ? null : p.path[0] === -1 ? "notes" : "slide");

/** A place of now as it stands in the file given back; null where it is gone there. */
function inFile(into: Difference, at: Place | null): { readonly at: Place; readonly line: Line } | null {
  const to = at === null ? null : placeAcross(into.diff, into.turned, at);
  return to === null ? null : { at: to, line: lineAt(into.now.lines, to) };
}

/** A clash with the line's text in the three files, and where it stands in the file given back. */
function clashOf(c: Clashed, did: Difference, into: Difference): DeckClash {
  const { act } = c;
  const [inBase, inTheirs] = did.turned ? [act.b, act.a] : [act.a, act.b];
  const told = did.told.get(act);
  const what = act.what?.[did.turned ? 1 : 0];
  const at = c.now === null || c.now.slide === null ? null : lineAt(into.old.lines, c.now);
  // A line that `now` cut in two has its words on all of these.
  const line = at === null || c.more === undefined ? at : { ...at, text: [at, ...c.more.map((p) => lineAt(into.old.lines, p))].map((l) => l.text ?? "").join("\n") };
  // The words of a diagram are told together, as they stand on the lines under its own.
  const points = act.kind !== "text" || act.words === undefined || c.now?.slide == null ? [] : into.old.lines(c.now.slide).filter((l) => l.under === line?.line && l.point !== undefined);
  const own = line === null || points.length === 0 ? line : { ...line, text: points.flatMap((l) => l.words?.split("\n") ?? []).join(" · ") };
  const file = inFile(into, c.now);
  const [place, here] = file === null ? [inTheirs ?? inBase, inTheirs === null ? told?.was : told?.now] : [file.at, file.line];
  return {
    id: told?.id ?? "",
    kind: !isWhole(act.kind) ? act.kind : inBase === null ? "added" : "removed",
    part: partOf(place),
    line: here?.line ?? null,
    slide: place === null || place.slide === null ? null : place.slide + 1,
    slideId: here?.slideId ?? null,
    shape: here?.shape ?? null,
    base: told?.was.text ?? null,
    theirs: told?.now.text ?? null,
    now: own?.text ?? (own !== null && own.laid.length > 0 ? own.laid.map((l) => l.text).join("\n") : null) ?? (act.key === undefined ? null : deckSaid(into.old.file.side, act.key)),
    stands: c.stands,
    ...(what === undefined ? {} : { what }),
    ...(c.comments === undefined ? {} : { comments: c.comments }),
  };
}

/** So many words are named in a refusal, which has all of them beside. */
const NAMED = 5;
const refuse = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

export async function joinDeck(versions: Versions, { only, prefer = "now" }: JoinOptions): Promise<DeckJoined | Refused> {
  const first = openedDeck(versions.base, { name: "base" });
  const like = first.ok ? first.file : undefined;
  const files = [first, openedDeck(versions.theirs, { name: "theirs", like }), openedDeck(versions.now, { name: "now", like })];
  const [base, theirs, now] = files.flatMap((f) => (f.ok ? [f.file] : []));
  if (base === undefined || theirs === undefined || now === undefined) return { ok: false, refused: files.flatMap((f): Refusal[] => (f.ok ? [] : [f.refused])) };
  const did = differenceOf(sideIn(base), sideIn(theirs));
  const known = new Set([...did.told.values()].map((t) => t.id));
  const unknown = only?.filter((id) => !known.has(id)) ?? [];
  const wanted = only === undefined ? null : new Set(only);
  const apart: Note[] = [];
  const idOf = (act: Act): string => did.told.get(act)?.id ?? "";
  for (const ids of wanted === null ? [] : actsTogether(did.diff, did.acts).map((acts) => acts.map(idOf))) {
    const asked = ids.filter((id) => wanted?.has(id));
    if (asked.length === ids.length) continue;
    for (const id of asked) {
      wanted?.delete(id);
      const others = ids.filter((x) => !asked.includes(x));
      apart.push({ code: "not_alone", line: null, said: `The change ${id} comes and goes with ${others.join(" and ")}: name ${others.length > 1 ? "those" : "that"} too.` });
    }
  }
  const made = joinDecks(walkedFrom(did.diff, did.acts, did.turned), base.side, now.side, { prefer, wanted: (act) => wanted === null || wanted.has(idOf(act)) });
  const fault = (why: string): Refused => refuse("not_joined", `The files could not be made one: ${why}. That is a fault of ao.`);
  if (!made.ok) return fault(made.why);
  let file: DeckFile = now;
  if (made.bytes !== null) {
    const result = openedDeck(made.bytes, { like: now });
    if (!result.ok) return fault(result.refused.said.replace(/\.$/u, ""));
    file = result.file;
  }
  if (made.bytes !== null) {
    const acts = did.acts.all.map((act) => ({ act, base: did.turned ? act.b : act.a, theirs: did.turned ? act.a : act.b }));
    const asked = acts.filter(({ act }) => wanted === null || wanted.has(idOf(act)));
    const { lost, misplaced } = unaccounted({ base: base.side, theirs: theirs.side, now: now.side, file: file.side, acts: asked, own: made.own, isAnew: did.diff.ctx.rewritten, whole: wanted === null, clashes: made.clashes });
    const first = (words: readonly string[]): string => words.slice(0, NAMED).map((w) => `"${w}"`).join(", ");
    const wrong = (code: string, said: string, words: readonly string[]): Refused => ({ ok: false, refused: [{ edit: null, code, said: `The files could not be made one: ${said}, and no clash says so. That is a fault of ao.`, words }] });
    if (lost.length > 0) return wrong("words_lost", `${first(lost)} would stand in the file another number of times than the two sides have it`, lost);
    if (misplaced.length > 0) return wrong("words_misplaced", `${first(misplaced)} would stand in the file beside other words than in \`theirs\``, misplaced);
  }
  const [into, left] = [differenceOf(sideIn(now), sideIn(file)), differenceOf(sideIn(theirs), sideIn(file))];
  // What was so in `theirs` its own editor knows of.
  const wrong = made.bytes === null ? [] : newMisfits(into);
  const wrongToBoth = wrong.length === 0 ? [] : newMisfits(left).filter((n) => wrong.some((w) => w.said === n.said));
  return {
    ok: true,
    format: "deck",
    file: made.bytes ?? versions.now,
    changes: changesOf(into),
    clashes: made.clashes.map((c) => clashOf(c, did, into)),
    differs: changesOf(left),
    moved: movedOf(into),
    movedFromTheirs: movedThrough(left, made.went),
    notes: [
      ...unknownIds(unknown),
      ...apart,
      ...programNotes(did),
      ...notesFor(into),
      ...made.notes.map(({ code, said, at }): Note => ({ code, line: inFile(into, at)?.line.line ?? null, said })),
      ...wrongToBoth,
      ...(made.bytes === null ? [] : signatureNotes(now.side.doc, "`now`")),
    ],
  };
}

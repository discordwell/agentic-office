// joinDeck: what `theirs` did to `base` put onto `now`, with what clashed, what came over, and what somebody who has
// `theirs` open has still to take in.
import { deckSaid, placeAcross, type Place } from "@agentic-office/service/core/deck-compare";
import { joinDecks, walkedFrom, type Clashed } from "@agentic-office/service/core/deck-join";
import { isSigned } from "../file.ts";
import type { JoinOptions, Note, Refusal, Refused, Versions } from "../types.ts";
import { changesOf, differenceOf, movedOf, notesFor, programNotes, type Difference } from "./compare.ts";
import { openedDeck, type DeckFile } from "./open.ts";
import { lineAt, sideIn, type Line } from "./places.ts";
import type { DeckClash, DeckJoined } from "../deck/types.ts";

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
  const own = c.now === null || c.now.slide === null ? null : lineAt(into.old.lines, c.now);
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
  };
}

const refuse = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });
const SIGNATURE_BROKEN: Note = { code: "signature_broken", line: null, said: "`now` was signed, and its signature does not hold for the file with these changes." };

export async function joinDeck(versions: Versions, { only, prefer = "now" }: JoinOptions): Promise<DeckJoined | Refused> {
  const files = (["base", "theirs", "now"] as const).map((name) => openedDeck(versions[name], name));
  const [base, theirs, now] = files.flatMap((f) => (f.ok ? [f.file] : []));
  if (base === undefined || theirs === undefined || now === undefined) return { ok: false, refused: files.flatMap((f): Refusal[] => (f.ok ? [] : [f.refused])) };
  const did = differenceOf(sideIn(base), sideIn(theirs));
  const known = new Set([...did.told.values()].map((t) => t.id));
  const unknown = only?.filter((id) => !known.has(id)) ?? [];
  const wanted = only === undefined ? null : new Set(only);
  const made = joinDecks(walkedFrom(did.diff, did.acts, did.turned), base.side, now.side, { prefer, wanted: (act) => wanted === null || wanted.has(did.told.get(act)?.id ?? "") });
  const fault = (why: string): Refused => refuse("not_joined", `The files could not be made one: ${why}. That is a fault of ao.`);
  if (!made.ok) return fault(made.why);
  let file: DeckFile = now;
  if (made.bytes !== null) {
    const result = openedDeck(made.bytes);
    if (!result.ok) return fault(result.refused.said.replace(/\.$/u, ""));
    file = result.file;
  }
  const [into, left] = [differenceOf(sideIn(now), sideIn(file)), differenceOf(sideIn(theirs), sideIn(file))];
  return {
    ok: true,
    format: "deck",
    file: made.bytes ?? versions.now,
    changes: changesOf(into),
    clashes: made.clashes.map((c) => clashOf(c, did, into)),
    differs: changesOf(left),
    moved: movedOf(left),
    notes: [
      ...unknown.map((id): Note => ({ code: "change_unknown", line: null, said: `The two files \`base\` and \`theirs\` have no change ${id} between them: nothing came over for it.` })),
      ...programNotes(did),
      ...notesFor(into),
      ...made.notes.map(({ code, said, at }): Note => ({ code, line: inFile(into, at)?.line.line ?? null, said })),
      ...(made.bytes !== null && isSigned(now.side.doc) ? [SIGNATURE_BROKEN] : []),
    ],
  };
}

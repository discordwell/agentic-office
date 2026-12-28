// joinDeck: what `theirs` did to `base` put onto `now`, with what clashed, what came over, and what somebody who has
// `theirs` open has still to take in.
import { joinDecks, walkedFrom } from "@agentic-office/service/core/deck-join";
import { deckSaid } from "@agentic-office/service/core/deck-compare";
import type { JoinOptions, Refusal, Refused, Versions } from "../types.ts";
import { changesOf, differenceOf, notesFor, type Difference } from "./pairs.ts";
import { openedDeck, type DeckFile } from "./open.ts";
import { lineAt, linesIn } from "./places.ts";
import type { DeckClash, DeckJoined } from "./types.ts";

type Clashed = Extract<ReturnType<typeof joinDecks>, { ok: true }>["clashes"][number];

/** A clash with the line's text in the three files, and where it stands in the file given back. */
function clashOf(c: Clashed, d: Difference, base: DeckFile, theirs: DeckFile, now: DeckFile): DeckClash {
  const [inBase, inTheirs] = d.turned ? [c.act.b, c.act.a] : [c.act.a, c.act.b];
  const [b, t] = [inBase === null ? null : lineAt(linesIn(base), inBase), inTheirs === null ? null : lineAt(linesIn(theirs), inTheirs)];
  const n = c.now === null ? null : lineAt(linesIn(now), c.now);
  // What no line holds has its words beside it.
  const { words, key } = c.act;
  const what = c.act.what?.[d.turned ? 1 : 0];
  const [place, here] = [c.now ?? inTheirs ?? inBase, n ?? t ?? b];
  return {
    id: d.ids.get(c.act) ?? "",
    kind: c.act.kind !== "added" && c.act.kind !== "removed" ? c.act.kind : inBase === null ? "added" : "removed",
    part: place === null || place.slide === null ? null : place.path[0] === -1 ? "notes" : "slide",
    line: here?.line ?? null,
    slide: place === null || place.slide === null ? null : place.slide + 1,
    slideId: here?.slideId ?? null,
    shape: here?.shape ?? null,
    base: b?.text ?? words?.[d.turned ? 1 : 0] ?? null,
    theirs: t?.text ?? words?.[d.turned ? 0 : 1] ?? null,
    now: n?.text ?? (key === undefined ? null : deckSaid(now.side, key)),
    stands: c.stands,
    ...(what === undefined ? {} : { what }),
  };
}

const refuse = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

export async function joinDeck(versions: Versions, options: JoinOptions): Promise<DeckJoined | Refused> {
  const files = (["base", "theirs", "now"] as const).map((name) => openedDeck(versions[name], name));
  const refused = files.flatMap((f): Refusal[] => (f.ok ? [] : [f.refused]));
  const [base, theirs, now] = files.flatMap((f) => (f.ok ? [f.file] : []));
  if (base === undefined || theirs === undefined || now === undefined) return { ok: false, refused };
  const d = differenceOf(base, theirs);
  const { only, prefer = "now" } = options;
  const known = new Set(d.ids.values());
  const unknown = only?.filter((id) => !known.has(id)) ?? [];
  if (unknown.length > 0) return refuse("change_unknown", `The two files \`base\` and \`theirs\` have no change ${unknown.join(", ")} between them.`);
  const wanted = only === undefined ? null : new Set(only);
  const made = joinDecks(walkedFrom(d.diff, d.acts, d.turned), base.side, now.side, { prefer, wanted: (act) => wanted === null || wanted.has(d.ids.get(act) ?? "") });
  if (!made.ok) return refuse("core_fault", `The two versions could not be written as one deck: ${made.why}. Nothing was changed.`);
  const result = made.bytes === null ? now : openedDeck(made.bytes);
  const file = "ok" in result ? (result.ok ? result.file : null) : result;
  if (file === null) return refuse("core_fault", "The two versions could not be written as one deck that opens. Nothing was changed.");
  return {
    ok: true,
    format: "deck",
    file: made.bytes ?? versions.now,
    changes: made.bytes === null ? [] : changesOf(differenceOf(now, file), now, file),
    clashes: made.clashes.map((c) => clashOf(c, d, base, theirs, now)),
    differs: changesOf(differenceOf(theirs, file), theirs, file),
    notes: [...notesFor(d), ...made.notes.map(({ code, said, at }) => ({ code, line: at === null ? null : lineAt(linesIn(now), at).line, said }))],
  };
}

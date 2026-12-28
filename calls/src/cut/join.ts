// join with a cut: what somebody made of a small file goes onto the whole file it was cut from. The three small files, the
// cut, what was made of it, and the same lines of the whole file as it is now, are joined as any three; what that changed
// is written into the whole file (core/cut/paste.ts), of which nothing else is looked at.
import { cutDocument, pasteCut, type Standing } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { holdFile, isSigned, openedFile, type WordFile } from "../file.ts";
import { joinWord } from "../join/join.ts";
import { linesOf } from "../session.ts";
import type { CutFile, CutVersions, JoinOptions, Note, Places, Refused, Versions, WordJoined } from "../types.ts";
import { found } from "./found.ts";

const refusal = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

/** Whether a program's `base` is a cut and not a whole file. */
export const isOfCut = (files: Versions | CutVersions): files is CutVersions => {
  const base: unknown = files.base;
  return typeof base === "object" && base !== null && !(base instanceof Uint8Array) && "file" in base && "places" in base;
};

/** Whether this is what `cut` gives: it may have been kept as JSON, and come back in another form. */
function arePlaces(x: unknown): x is Places {
  if (typeof x !== "object" || x === null) return false;
  const { of, blocks, lists, sections } = x as Readonly<Record<string, unknown>>;
  const has = (some: unknown, names: readonly string[]): boolean => Array.isArray(some) && some.every((one: unknown) => typeof one === "object" && one !== null && names.every((k) => Number.isInteger((one as Readonly<Record<string, unknown>>)[k])));
  const parts = Array.isArray(blocks) && blocks.every((b: unknown) => typeof (b as { partName?: unknown } | null)?.partName === "string");
  return typeof of === "string" && parts && has(blocks, ["at", "cutAt", "count"]) && has(lists, ["list", "of"]) && Array.isArray(sections);
}

const standingOf = ({ blocks, lists, sections }: Places): Standing => ({
  blocks: blocks.map(({ partName, at, cutAt, count }) => ({ part: partName as PartName, at, cutAt, count })),
  lists: lists.map((l) => ({ numId: l.list, from: l.of })),
  sections,
});
const placesOf = (of: string, { blocks, lists, sections }: Standing): Places => ({
  of,
  blocks: blocks.map(({ part, at, cutAt, count }) => ({ partName: part, at, cutAt, count })),
  lists: lists.map((l) => ({ list: l.numId, of: l.from })),
  sections,
});

/** The lines of the cut as the whole file has them now. */
interface Here {
  readonly file: Uint8Array;
  readonly stands: Standing;
  readonly notes: readonly Note[];
}

async function linesNow(long: WordFile, base: CutFile): Promise<Here | Refused> {
  // Where the file is still the one it was cut from, the cut is its lines as they are.
  if (base.places.of === long.open.hash) return { file: base.file, stands: standingOf(base.places), notes: [] };
  const small = openedFile(base.file);
  if (!small.ok) return { ok: false, refused: [small.refused] };
  const all = found(await linesOf(small.file), base.places, await linesOf(long));
  const lines = all.flatMap((x) => x.now ?? []);
  if (lines.length === 0) return refusal("lines_gone", "None of the cut's lines stands in `now` any more, so what was made of them has no place there: cut the lines anew, or put the words in with `change`.");
  const made = cutDocument(long.doc, lines);
  if (!made.ok) return refusal("not_joined", `The lines of \`now\` do not make a file that opens: ${made.refusal.detail}. That is a fault of ao.`);
  const notes = all.flatMap(({ line, now }): Note[] =>
    now !== null || line === undefined ? [] : [{ code: "line_gone", line: null, said: `A line of the cut stands in \`now\` no more: "${line.text.slice(0, 80)}". It was taken out there, or made one that is not like it.` }],
  );
  return { file: made.bytes, stands: { blocks: made.places, lists: made.lists, sections: made.sections }, notes };
}

export async function joinCut({ base, theirs, now }: CutVersions, options: JoinOptions): Promise<WordJoined | Refused> {
  if (!(base.file instanceof Uint8Array) || !(base.shown === undefined || base.shown instanceof Uint8Array) || !arePlaces(base.places)) return refusal("places_unread", "`base` is a cut: { file, places }, as `cut` or an earlier `join` gave them.");
  const long = openedFile(now);
  if (!long.ok) return { ok: false, refused: [{ ...long.refused, said: `\`now\`: ${long.refused.said}` }] };
  const here = await linesNow(long.file, base);
  if ("ok" in here) return here;
  const r = await joinWord({ base: base.shown ?? base.file, theirs, now: here.file }, options);
  if (!r.ok) return r;
  const notes = [...r.notes, ...here.notes];
  const as = (file: Uint8Array, hash: string, small: Uint8Array, stands: Standing, more: readonly Note[]): WordJoined => ({ ...r, file, cut: { file: small, places: placesOf(hash, stands) }, notes: [...notes, ...more] });
  if (r.file === here.file) return as(now, long.file.open.hash, here.file, here.stands, []);
  const [was, is] = [openedFile(here.file), openedFile(r.file)];
  if (!was.ok || !is.ok) return refusal("not_joined", "The lines of the cut do not open as they were joined. That is a fault of ao.");
  const made = pasteCut(long.file.doc, was.file.doc, here.stands, is.file.doc);
  if (!made.ok)
    return made.why === "columns"
      ? refusal("table_in_part", "The cut has some rows of a table, and `theirs` gave them other columns, which the rows it does not have would lack: cut the whole table and join that.")
      : refusal("not_joined", `The lines could not be written into the whole file: ${made.why.detail}. That is a fault of ao.`);
  const { hash } = holdFile(made.bytes, made.doc);
  const signed: Note[] = isSigned(long.file.doc) ? [{ code: "signature_broken", line: null, said: "`now` was signed, and its signature does not hold for the file with these changes." }] : [];
  return as(made.bytes, hash, r.file, made.stands, signed);
}

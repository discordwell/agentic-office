// join with a cut: what somebody made of a small file goes onto the whole file it was cut from. The three small files, the
// cut, what was made of it, and the same lines of the whole file as it is now, are joined as any three; what that changed
// is written into the whole file (core/cut/paste.ts), of which nothing else is looked at.
import { cutSteps, foundIn, pasteCut, type PlaceIn, type Standing } from "@agentic-office/service/core";
import { giveWay, inTurns } from "@agentic-office/contracts/turns";
import type { PartName } from "@agentic-office/types";
import { holdFile, isSigned, openedFile, type WordFile } from "../file.ts";
import { joinWord } from "../join/join.ts";
import type { CutFile, CutVersions, JoinOptions, Note, Places, Refused, Versions, WordJoined } from "../types.ts";
import { placesOf } from "./cut.ts";

const refusal = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

/** Whether a program's `base` is a cut and not a whole file. */
export const isOfCut = (files: Versions | CutVersions): files is CutVersions => {
  const base: unknown = files.base;
  return typeof base === "object" && base !== null && !(base instanceof Uint8Array) && "file" in base && "places" in base;
};

type Fields = Readonly<Record<string, unknown>>;
const isList = (x: unknown, holds: (one: Fields) => boolean): boolean => Array.isArray(x) && x.every((one: unknown) => typeof one === "object" && one !== null && holds(one as Fields));
const isNumber = (x: unknown): boolean => Number.isInteger(x) && (x as number) >= 0;
const areTexts = (one: Fields, names: readonly string[]): boolean => names.every((k) => typeof one[k] === "string");

/** Whether this is what `cut` gives: it may have been kept as JSON, and come back in another form. */
function arePlaces(x: unknown): x is Places {
  if (typeof x !== "object" || x === null) return false;
  const { of, blocks, lists, sections, renamed = [], beside = [] } = x as Fields;
  return (
    typeof of === "string" &&
    isList(blocks, (b) => areTexts(b, ["partName"]) && ["at", "cutAt", "count"].every((k) => isNumber(b[k]))) &&
    (blocks as readonly unknown[]).length > 0 &&
    isList(lists, (l) => isNumber(l["list"]) && isNumber(l["of"])) &&
    Array.isArray(sections) &&
    sections.every((k: unknown) => k === null || isNumber(k)) &&
    isList(renamed, (r) => areTexts(r, ["what", "cut", "of"])) &&
    isList(beside, (b) => areTexts(b, ["partName", "words"]) && isNumber(b["at"]) && (b["para"] === null || typeof b["para"] === "string"))
  );
}

const standingOf = ({ blocks, lists, sections, renamed = [], beside = [] }: Places): Standing => ({
  blocks: blocks.map(({ partName, at, cutAt, count }) => ({ part: partName as PartName, at, cutAt, count })),
  lists: lists.map((l) => ({ numId: l.list, from: l.of })),
  sections,
  renamed,
  beside: beside.map(({ partName, at, para, words }) => ({ part: partName as PartName, at, para, words })),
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
  const small = await openedFile(base.file);
  if (!small.ok) return { ok: false, refused: [small.refused] };
  const all = foundIn(small.file.doc, standingOf(base.places), long.doc);
  const asked = all.flatMap((x) => x.asked);
  if (asked.length === 0) return refusal("lines_gone", "None of the cut's lines is found in `now` any more, so what was made of them has no place there: cut the lines anew, or put the words in with `change`.");
  const made = await inTurns(cutSteps(long.doc, asked));
  if (!made.ok) return refusal("not_joined", `The lines of \`now\` do not make a file that opens: ${made.refusal.detail}. That is a fault of ao.`);
  const notes = all.flatMap(({ asked: has, words }): Note[] =>
    has.length > 0 || words === "" ? [] : [{ code: "line_gone", line: null, said: `A line of the cut is not found in \`now\` any more: "${words.slice(0, 80)}". It was taken out there, or made one that is not like it.` }],
  );
  return { file: made.bytes, stands: { blocks: made.places, lists: made.lists, sections: made.sections, renamed: [], beside: made.beside }, notes };
}

export async function joinCut({ base, theirs, now }: CutVersions, options: JoinOptions): Promise<WordJoined | Refused> {
  if (!(base.file instanceof Uint8Array) || !(base.shown === undefined || base.shown instanceof Uint8Array) || !arePlaces(base.places)) return refusal("places_unread", "`base` is a cut: { file, places }, as `cut` or an earlier `join` gave them.");
  const long = await openedFile(now);
  if (!long.ok) return { ok: false, refused: [{ ...long.refused, said: `\`now\`: ${long.refused.said}` }] };
  const here = await linesNow(long.file, base);
  if ("ok" in here) return here;
  const r = await joinWord({ base: base.shown ?? base.file, theirs, now: here.file }, options);
  if (!r.ok) return r;
  const notes = [...r.notes, ...here.notes];
  const as = (file: Uint8Array, hash: string, small: Uint8Array, stands: Standing, more: readonly Note[]): WordJoined => ({ ...r, file, cut: { file: small, places: placesOf(hash, stands) }, notes: [...notes, ...more] });
  if (r.file === here.file) return as(now, long.file.open.hash, here.file, here.stands, []);
  const [was, is] = [await openedFile(here.file), await openedFile(r.file)];
  if (!was.ok || !is.ok) return refusal("not_joined", "The lines of the cut do not open as they were joined. That is a fault of ao.");
  await giveWay();
  const made = pasteCut(long.file.doc, was.file.doc, here.stands, is.file.doc);
  if (!made.ok) {
    if (made.why === "places") return refusal("places_unread", "`base.places` does not say where the lines of `base.file` stand in `now`: give both as `cut` or an earlier `join` gave them.");
    if (made.why === "columns") return refusal("table_in_part", "The cut has some rows of a table, and `theirs` gave them other columns, which the rows it does not have would lack: cut the whole table and join that.");
    return refusal("not_joined", `The lines could not be written into the whole file: ${made.why.detail}. That is a fault of ao.`);
  }
  const { hash } = holdFile(made.bytes, made.doc);
  const signed: Note[] = isSigned(long.file.doc) ? [{ code: "signature_broken", line: null, said: "`now` was signed, and its signature does not hold for the file with these changes." }] : [];
  // A table of which the cut had some rows does not go or come with them.
  const parted = (some: readonly PlaceIn[], text: string | null, partName: string | null, at: number | null): boolean => text?.includes("⟦table") === true && some.some((t) => t.part === partName && t.at === at);
  const changes = r.changes.filter((c) => (c.kind === "removed" ? !parted(made.parted.went, c.was, c.oldPartName, c.oldAt) : c.kind !== "added" || !parted(made.parted.came, c.now, c.partName, c.at)));
  return { ...as(made.bytes, hash, r.file, made.stands, signed), changes };
}

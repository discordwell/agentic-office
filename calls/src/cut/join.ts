// join with a cut: what somebody made of a small file goes onto the whole file it was cut from. The three small files, the
// cut, what was made of it, and the same lines of the whole file as it is now, are joined as any three; what that changed
// is written into the whole file (core/cut/paste.ts), of which nothing else is looked at.
import {
  askedAt,
  blankOf,
  brokenMarks,
  commentsIn,
  cutSteps,
  foundIn,
  mainDocumentPart,
  onNothing,
  partXml,
  pasteCut,
  readDocument,
  replaceParts,
  savePackage,
  withLine,
  withoutLeftRanges,
  withLists,
  withoutLine,
  withoutLines,
  type Along,
  type Broken,
  type CutOutcome,
  type Standing,
} from "@agentic-office/service/core";
import type { OpenDocument } from "@agentic-office/contracts";
import { giveWay, inTurns } from "@agentic-office/contracts/turns";
import { tracksChanges } from "@agentic-office/service/ao";
import type { PartName } from "@agentic-office/types";
import { compareWord } from "../compare/compare.ts";
import { openedFile, writtenFile, type WordFile } from "../file.ts";
import { joinWord, stampOf } from "../join/join.ts";
import { signatureNotes } from "../kept.ts";
import { linesOnFrom } from "../session.ts";
import type { CutFile, CutVersions, JoinOptions, Note, Places, Refused, Versions, WordChange, WordJoined } from "../types.ts";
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
  const { of, blocks, lists, sections, renamed = [], beside = [], ends = [] } = x as Fields;
  return (
    typeof of === "string" &&
    isList(blocks, (b) => areTexts(b, ["partName"]) && ["at", "cutAt", "count"].every((k) => isNumber(b[k])) && (b["gone"] === undefined || (Array.isArray(b["gone"]) && b["gone"].every((w: unknown) => typeof w === "string")))) &&
    (blocks as readonly unknown[]).length > 0 &&
    isList(lists, (l) => isNumber(l["list"]) && isNumber(l["of"])) &&
    Array.isArray(sections) &&
    sections.every((k: unknown) => k === null || isNumber(k)) &&
    isList(renamed, (r) => areTexts(r, ["what", "cut", "of"])) &&
    isList(beside, (b) => areTexts(b, ["partName", "words"]) && isNumber(b["at"]) && (b["para"] === null || typeof b["para"] === "string")) &&
    isList(ends, (e) => areTexts(e, ["line", "section"]) && Array.isArray(e["on"]) && e["on"].every((w: unknown) => typeof w === "string"))
  );
}

const standingOf = ({ blocks, lists, sections, renamed = [], beside = [], ends }: Places): Standing => ({
  blocks: blocks.map(({ partName, at, cutAt, count, gone, shown }) => ({ part: partName as PartName, at, cutAt, count, ...(gone === undefined ? {} : { gone }), ...(shown === true ? { shown } : {}) })),
  lists: lists.map((l) => ({ numId: l.list, from: l.of })),
  sections,
  renamed,
  beside: beside.map(({ partName, at, para, words }) => ({ part: partName as PartName, at, para, words })),
  ends,
});

/** The lines of the cut as the whole file has them now. */
interface Here {
  readonly file: Uint8Array;
  readonly stands: Standing;
  readonly notes: readonly Note[];
  /** None of the cut's lines is there any more: the small file has no words of the whole one. */
  readonly bare?: true;
}

async function linesNow(long: WordFile, base: CutFile, theirs: Uint8Array): Promise<Here | Refused> {
  // Where the file is still the one it was cut from, the cut is its lines as they are.
  if (base.places.of === long.open.hash) return { file: base.file, stands: standingOf(base.places), notes: [] };
  const small = await openedFile(base.file);
  if (!small.ok) return { ok: false, refused: [small.refused] };
  const changed = await openedFile(theirs);
  if (!changed.ok) return { ok: false, refused: [{ ...changed.refused, said: `\`theirs\`: ${changed.refused.said}` }] };
  const stood = standingOf(base.places);
  const { blocks: all, beside } = foundIn(small.file.doc, stood, long.doc, changed.file.doc);
  const asked = all.flatMap((x) => x.asked);
  const typed = all.some((x) => x.spot !== null);
  if (asked.length === 0 && !typed && all.some((x) => x.lost)) return refusal("lines_gone", "Neither the cut's lines nor those that stood beside them are found in `now` any more, so what was made of them has no place there: cut the lines anew, or put the words in with `change`.");
  const spots = all.flatMap(({ spot }) => spot ?? []);
  const notes = all.flatMap(({ asked: has, words }): Note[] =>
    has.length > 0 || words === "" ? [] : [{ code: "line_gone", line: null, said: `A line of the cut is not found in \`now\` any more: "${words.slice(0, 80)}". It was taken out there, or made one that is not like it.` }],
  );
  const main = mainDocumentPart(small.file.doc);
  const bare = asked.length === 0 && stood.blocks.every((b) => b.part === main) ? withoutLines(small.file.doc) : null;
  // A cut of no line has no paper either: it is the small file as it was, without its lines.
  if (bare !== null) return { file: bare, stands: { ...stood, blocks: spots.map((spot) => ({ ...spot, cutAt: 0, count: 0 })), sections: [stood.sections.at(-1) ?? null], beside }, notes, bare: true };
  // A header of which every line of the cut is out has to be there still for one that comes back, blank as the cut has it.
  const heads = spots.filter((s) => s.part !== main && !stood.blocks.some((b, k) => b.part === s.part && (all[k]?.asked.length ?? 0) > 0));
  const besides = heads.flatMap(({ part, at }) => [at - 1, at].map((k) => (k < 0 ? [] : (askedAt(long.doc, { part, at: k }) ?? []))).find((x) => x.length > 0) ?? []);
  const made = await inTurns(cutSteps(long.doc, [...asked, ...besides], alongOf(small.file.doc, base.places)));
  if (!made.ok) return refusal("not_joined", `The lines of \`now\` do not make a file that opens: ${made.refusal.detail}. That is a fault of ao.`);
  // Words typed into a line that was taken out go where it stood.
  const laid = await headed(laidAs(made, spots, beside, all.flatMap((x) => [...(x.emptied === undefined ? [] : [x.emptied]), ...(x.shown === undefined ? [] : [{ ...x.shown, shown: true as const }])])), small.file.doc, stood, new Set(heads.map((s) => s.part)));
  return { ...(await listed(laid, small.file.doc, stood)), notes };
}

/** The styles and lists that a small file has, by their names in the whole one: a line that comes back finds its own. */
function alongOf(small: OpenDocument, { lists }: Pick<Places, "lists">): Along {
  const { sheet, numbering } = readDocument(small);
  const of = new Map(lists.map((l) => [l.list, l.of] as const));
  return { styles: [...sheet.byId.keys()], lists: [...numbering.nums.keys()].map((id) => of.get(id) ?? id) };
}

/** The lines as they are now, with these headers and footers as the cut has them: with none of the whole file's lines. */
async function headed(laid: Pick<Here, "file" | "stands">, small: OpenDocument, { renamed }: Standing, heads: ReadonlySet<PartName>): Promise<Pick<Here, "file" | "stands">> {
  const opened = heads.size === 0 ? null : await openedFile(laid.file);
  if (opened?.ok !== true) return laid;
  const texts = [...heads].flatMap((part) => {
    const own = partXml(small, renamed.find((r) => r.what === "part" && r.of === part)?.cut ?? part);
    return own?.ok === true ? [{ part, text: own.xml.text }] : [];
  });
  const made = replaceParts(opened.file.doc, texts);
  return made.ok ? { file: savePackage(made.doc), stands: { ...laid.stands, blocks: laid.stands.blocks.filter((b) => b.count === 0 || !heads.has(b.part)) } } : laid;
}

/** The lines as they are now, with the lists that the small file knew and none of them is in, and the ends of sections that are out. */
async function listed({ file, stands: laid }: Pick<Here, "file" | "stands">, small: OpenDocument, stood: Standing): Promise<Pick<Here, "file" | "stands">> {
  const stands = { ...laid, ends: stood.ends };
  const opened = await openedFile(file);
  const made = opened.ok ? withLists(opened.file.doc, small) : null;
  if (made === null) return { file, stands };
  const of = new Map(stood.lists.map((l) => [l.numId, l.from] as const));
  const more = made.lists.flatMap((numId) => (of.has(numId) && !stands.lists.some((l) => l.numId === numId) ? [{ numId, from: of.get(numId) ?? numId }] : []));
  return { file: made.bytes, stands: { ...stands, lists: [...stands.lists, ...more] } };
}

/** A cut with the places in the whole file at which it has nothing, though something of it stood there. */
function laidAs(made: Extract<CutOutcome, { ok: true }>, spots: readonly Pick<Standing["blocks"][number], "part" | "at" | "gone">[], known: Standing["beside"], told: readonly Pick<Standing["blocks"][number], "part" | "at" | "gone" | "shown">[]): Pick<Here, "file" | "stands"> {
  const nothing = spots.map(({ part, at, gone = [] }) => {
    const before = made.places.filter((p) => p.part === part && p.at + p.count <= at);
    return { part, at, gone, cutAt: Math.max(0, ...before.map((p) => p.cutAt + p.count)), count: 0 };
  });
  // What an empty line was, and which are only shown.
  const toldOf = (p: { readonly part: PartName; readonly at: number }): Pick<Standing["blocks"][number], "gone" | "shown"> => {
    const its = told.filter((e) => e.part === p.part && e.at === p.at);
    const gone = its.find((e) => e.gone !== undefined)?.gone;
    return { ...(gone === undefined ? {} : { gone }), ...(its.some((e) => e.shown === true) ? { shown: true } : {}) };
  };
  // The lines that such a place is found by again, beside those of the lines that are there.
  const more = spots.length === 0 ? [] : known.filter((x) => !made.beside.some((y) => y.part === x.part && y.at === x.at) && !made.places.some((p) => p.part === x.part && p.at <= x.at && x.at < p.at + p.count));
  const besides = [...made.beside, ...more];
  return { file: made.bytes, stands: { blocks: [...made.places.map((p) => ({ ...p, ...(p.count === 1 ? toldOf(p) : {}) })), ...nothing], lists: made.lists, sections: made.sections, renamed: [], beside: besides } };
}

/** The lines of the cut as the whole file has them, where the small one shows a number that is another one there. */
async function cutAgain(doc: OpenDocument, stood: Standing, small: OpenDocument, along: Along): Promise<Pick<Here, "file" | "stands"> | null> {
  const { blocks } = stood;
  const asked = blocks.flatMap((b) => Array.from({ length: b.count }, (_, k) => askedAt(doc, { part: b.part, at: b.at + k }) ?? []).flat());
  const made = await inTurns(cutSteps(doc, asked, along));
  return made.ok ? listed(laidAs(made, blocks.filter((b) => b.count === 0), stood.beside, blocks.filter((b) => b.count === 1 && (b.gone !== undefined || b.shown === true))), small, stood) : null;
}

/**
 * The three small files joined. Where one of them has no line of the whole file, each has one line more below, that all three
 * have (see core/cut/emptied.ts): the blank paragraph that such a file has is none of the whole file's.
 */
async function joinedLines(base: CutFile, theirs: Uint8Array, here: Here, options: JoinOptions): Promise<WordJoined | Refused> {
  const small = base.shown ?? base.file;
  const opened = [await openedFile(small), await openedFile(theirs), await openedFile(here.file)];
  const [b, t, h] = opened.flatMap((x) => (x.ok ? [x.file.doc] : []));
  const blanks = [b, t, h].map((doc) => (doc === undefined ? null : blankOf(doc)));
  // Words that somebody typed stand, though `now` has their line no more; an empty line does not bring it back.
  const how = here.bare === true && blanks[1] === null ? { ...options, prefer: "theirs" as const } : options;
  const plainly = (): Promise<WordJoined | Refused> => joinWord({ base: small, theirs, now: here.file }, how);
  if (b === undefined || t === undefined || h === undefined) return plainly();
  const main = mainDocumentPart(b);
  const none = !base.places.blocks.some((x) => x.partName === main && x.count > 0);
  // A blank paragraph that somebody left of a line of the cut is an empty line.
  const emptied = [blanks[0] !== null && none, blanks[1] !== null && none, blanks[2] !== null && !here.stands.blocks.some((x) => x.part === main && x.count > 0)];
  if (!emptied.includes(true) || !emptied.includes(false)) return plainly();
  const [x, y, z] = [withLine(b, emptied[0] === true), withLine(t, emptied[1] === true), withLine(h, emptied[2] === true)];
  if (x === null || y === null || z === null) return plainly();
  const r = await joinWord({ base: x, theirs: y, now: z }, how);
  if (!r.ok) return r;
  if (r.file === z) return { ...r, file: here.file };
  const made = await openedFile(r.file);
  const file = made.ok ? withoutLine(made.file.doc, blanks[1] ?? blanks[2] ?? null) : null;
  return file === null ? plainly() : { ...r, file };
}

/** Whether a line of the small file names a style or a list that only the whole one has. */
function lacks(small: OpenDocument, whole: OpenDocument): boolean {
  const [own, there] = [readDocument(small), readDocument(whole)];
  const named = (what: RegExp): Set<string> => new Set(own.stories.flatMap((s) => [...s.named.t.source.matchAll(what)].map((m) => m[1] ?? "")));
  return [...named(/<w:(?:pStyle|rStyle|tblStyle)\s+w:val="([^"]*)"/gu)].some((id) => !own.sheet.byId.has(id) && there.sheet.byId.has(id)) || [...named(/<w:numId\s+w:val="(\d+)"/gu)].some((id) => id !== "0" && !own.numbering.nums.has(Number(id)));
}

/** The changes without the blank paragraphs that a cut has for itself, as for the mark of a comment: they are no lines of the file. */
function ofLines(changes: readonly WordChange[], was: Standing, now: Standing): readonly WordChange[] {
  const isLine = ({ blocks }: Standing, part: string | null | undefined, at: number | null | undefined): boolean => blocks.some((b) => b.part === part && at != null && b.cutAt <= at && at < b.cutAt + b.count);
  return changes.filter((c) => !(c.kind === "added" && c.now === "" && !isLine(now, c.partName, c.at)) && !(c.kind === "removed" && c.was === "" && !isLine(was, c.oldPartName, c.oldAt)));
}

export async function joinCut({ base, theirs: given, now }: CutVersions, options: JoinOptions): Promise<WordJoined | Refused> {
  if (!(base.file instanceof Uint8Array) || !(base.shown === undefined || base.shown instanceof Uint8Array) || !arePlaces(base.places)) return refusal("places_unread", "`base` is a cut: { file, places }, as `cut` or an earlier `join` gave them.");
  const long = await openedFile(now);
  if (!long.ok) return { ok: false, refused: [{ ...long.refused, said: `\`now\`: ${long.refused.said}` }] };
  const written = await openedFile(given);
  const tidy = written.ok ? withoutLeftRanges(written.file.doc) : null;
  const theirs = tidy === null ? given : savePackage(tidy);
  const here = await linesNow(long.file, base, theirs);
  if ("ok" in here) return here;
  const lines = await joinedLines(base, theirs, here, options);
  if (!lines.ok) return lines;
  const r = lines;
  const notes = [...r.notes, ...here.notes];
  const as = (file: Uint8Array, hash: string, small: Uint8Array, stands: Standing, more: readonly Note[]): WordJoined => ({ ...r, file, cut: { file: small, places: placesOf(hash, stands) }, notes: [...notes, ...more] });
  if (r.file === here.file) return as(now, long.file.open.hash, here.file, here.stands, []);
  const [was, is] = [await openedFile(here.file), await openedFile(r.file)];
  if (!was.ok || !is.ok) return refusal("not_joined", "The lines of the cut do not open as they were joined. That is a fault of ao.");
  await giveWay();
  const { author, now: day = new Date() } = options;
  const stamp = (options.tracked ?? tracksChanges(is.file.doc)) ? stampOf(author, day) : null;
  const brought = await openedFile(theirs);
  if (!brought.ok) return { ok: false, refused: [{ ...brought.refused, said: `\`theirs\`: ${brought.refused.said}` }] };
  const made = pasteCut(long.file.doc, was.file.doc, here.stands, is.file.doc, stamp, brought.file.doc);
  if (!made.ok) {
    if (made.why === "places") return refusal("places_unread", "`base.places` does not say where the lines of `base.file` stand in `now`: give both as `cut` or an earlier `join` gave them.");
    if ("misplaced" in made.why) {
      const { misplaced: words } = made.why;
      const said = `A line of the cut would stand in another place of the whole file than its own ("${words.slice(0, 12).join(" ")}"), so nothing was written. That is a fault of ao and not of the files.`;
      return { ok: false, refused: [{ edit: null, code: "words_misplaced", said, words }] };
    }
    if ("words" in made.why) {
      const { words } = made.why;
      const said = `The whole file would not have ${words.slice(0, 5).map((w) => `"${w}"`).join(", ")} as often as was written, and nothing would say so, so nothing was written. That is a fault of ao and not of the files.`;
      return { ok: false, refused: [{ edit: null, code: "words_lost", said, words }] };
    }
    return refusal("not_joined", `The lines could not be written into the whole file: ${made.why.detail}. That is a fault of ao.`);
  }
  // Never a file with half a mark that neither side had so.
  const newly = (doc: OpenDocument, ...had: readonly OpenDocument[]): Broken[] => {
    if (!made.marked) return [];
    const known = new Set(had.flatMap(brokenMarks).map((b) => b.key));
    return brokenMarks(doc).filter((b) => !known.has(b.key));
  };
  const broken = newly(made.doc, long.file.doc, brought.file.doc);
  if (broken[0] !== undefined) return refusal("marks_broken", `The whole file would have a mark without its other half, of ${broken[0].said}, so nothing was written. That is a fault of ao and not of the files.`);
  const whole = await writtenFile(made.bytes, made.doc);
  if (!whole.ok) return refusal("not_joined", `The whole file with the lines in it does not open: ${whole.refused.said} That is a fault of ao.`);
  const { hash } = whole.file.open;
  // Whoever has read `now` reads this one next, and nearly all of its lines are those of `now`.
  await linesOnFrom(long.file, whole.file);
  const { inside, outside } = made.renewed;
  const more: Note[] = signatureNotes(long.file.doc, "`now`");
  if (outside > 0) more.push({ code: "numbers_renewed", line: null, said: `${outside === 1 ? "A line" : `${outside} lines`} of the whole file beside the cut named a number that is another one now, as of a clause or a caption, and ${outside === 1 ? "shows" : "show"} the new one.` });
  if (made.unshown.length > 0) more.push({ code: "header_unshown", line: null, said: `The end of a section went, and with it what no page shows any more: ${made.unshown.map((words) => `"${words.slice(0, 80)}"`).join(" and ")}. The pages before it have the header and footer of the section after it.` });
  if (made.bare > 0) more.push({ code: "header_missing", line: null, said: "The end of a section is back, and not the header or footer that went with it, as no page showed that any more: it stands in an earlier version of the file." });
  // A comment on more lines than the cut has goes from the small file with the one it had, and stays in the whole one.
  const stays = commentsIn(made.doc) === commentsIn(long.file.doc);
  const told = (changes: readonly WordChange[], now: Standing): readonly WordChange[] => ofLines(changes, here.stands, now).filter((c) => !(stays && c.kind === "uncommented"));
  // The small file shows a number or a comment as the whole one has it now, and has the styles and lists that a new line names.
  const again = inside > 0 || made.left || lacks(is.file.doc, made.doc) || onNothing(is.file.doc) > onNothing(was.file.doc) || newly(is.file.doc, was.file.doc).length > 0 ? await cutAgain(made.doc, made.stands, is.file.doc, alongOf(is.file.doc, placesOf(hash, made.stands))) : null;
  const kept = again ?? { file: made.small ?? r.file, stands: made.stands };
  const into = kept.file === r.file ? r : await compareWord(here.file, kept.file);
  return { ...as(made.bytes, hash, kept.file, kept.stands, more), changes: told(into.ok ? into.changes : r.changes, kept.stands) };
}

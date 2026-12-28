// change, of a PDF: the edits made in the file by the session that ao's save goes through, and what is different in the
// file they give, read from it anew.
import type { PagesFacts, PdfApplied } from "@agentic-office/contracts";
import { lineNamed } from "@agentic-office/service/ao/pdf";
import { Telling } from "@agentic-office/service/core/pdf/black";
import { wholeOf } from "@agentic-office/service/core/pdf/notes";
import { unsigned } from "@agentic-office/service/core/pdf/sig";
import { wordEdits } from "@agentic-office/service/core/pdf/words";
import { broughtBy, Lines, linesBy, unsaid } from "../stands.ts";
import type { ChangeOptions, Note, Refusal, Refused } from "../types.ts";
import { blamed } from "../blamed.ts";
import { aboutChanges } from "./about.ts";
import { blackedOut, type BlackMade } from "./black.ts";
import { changesOf, type Pair } from "./compare.ts";
import { askedOf, type Asked } from "./edits.ts";
import { linesOf, markName, pageName, unwritten } from "./lines.ts";
import { opened, type Opened, type PagesOf, type Read } from "./open.ts";
import { countsOf, pageNotes, pagesOp, readAfter, type PageList } from "./pages.ts";
import { openFile } from "../open.ts";
import { asTheyWere, facesOf, pairPages, withBlack } from "./same-pages.ts";
import { pagesTouched, type Beside } from "./touched.ts";
import { namesOf, placesOf, refusalOf, refuse } from "./said.ts";
import { openTurn, type By } from "./session.ts";
import { wordsWritten } from "./words.ts";
import type { PdfChange, PdfChanged, PdfHeld, PdfLine } from "./types.ts";

type Numbered = readonly (readonly [number, unknown])[];

const starts = (file: Uint8Array, head: Uint8Array): boolean => file.length >= head.length && Buffer.compare(file.subarray(0, head.length), head) === 0;

export async function changePdf(file: Uint8Array, edits: readonly unknown[], options: ChangeOptions): Promise<PdfChanged | Refused> {
  const unread = callUnread(edits, options);
  if (unread !== null) return { ok: false, refused: [unread] };
  const { author, allOrNothing = true, breakSignature = false, now = new Date() } = options;
  const beside = { from: await besideOf(edits), counts: await countsOf(edits) };
  const pagesOf: PagesOf = (doc) => pagesTouched(doc, edits, beside);
  const first = await mended(file, pagesOf);
  if (!first.ok) return { ok: false, refused: [first.refused] };
  let { read } = first;
  const fixed = unwritten(read);
  if (fixed !== null && edits.length > 0) return { ok: false, refused: [refuse(null, "file_fixed", `Nothing is written into this file: ${fixed}`)] };
  const before = linesOf(read);
  let lines = before;
  const refused: Refusal[] = [];
  const told = (): Refusal[] => [...refused].sort((a, b) => (a.edit ?? -1) - (b.edit ?? -1));
  let left: Numbered = [...edits.entries()];
  while (left.length > 0) {
    const asked = askedOf(left, read, lines, beside);
    const made = asked.refused.length > 0 ? null : await written(file, read, asked, { author, now });
    const why = made === null ? asked.refused : made.refused;
    if (breakSignature && read.model.signatures.length > 0 && why.some((r) => r.code === "signature_forbids")) {
      const bare = await withoutSignatures(read, pagesOf);
      if (bare !== null) {
        read = bare;
        lines = linesOf(read);
        continue;
      }
    }
    if (made !== null && why.length === 0) {
      const done = answer(file, first.read, before, made, asked, left, told());
      const lost = asked.black.asked.length > 0 ? [] : lostWords(left, asked, done.changes, before);
      if (lost.length > 0) {
        refused.push(...lost);
        if (allOrNothing) return { ok: false, refused: told() };
        left = left.filter(([k]) => !lost.some((r) => r.edit === k));
        continue;
      }
      heldAs(made);
      return read.model.signatures.length < first.read.model.signatures.length ? { ...done, notes: [...done.notes, SIGNATURES_OUT] } : done;
    }
    // What a signature forbids it forbids to all of them.
    const its = why.some((r) => r.code === "signature_forbids") ? why : await blamed(left, why, async (some) => {
      const own = askedOf(some, read, lines, beside);
      return own.refused.length > 0 ? own.refused : (await written(file, read, own, { author, now })).refused;
    });
    refused.push(...its);
    if (allOrNothing || its.some((r) => r.edit === null)) return { ok: false, refused: told() };
    const not = new Set(its.map((r) => r.edit));
    left = left.filter(([k]) => !not.has(k));
  }
  return { ok: true, format: "pdf", file, changes: [], notes: [], refused: told(), written: "as_given" };
}

/** What a call as a whole asks that cannot be read: a program may be in no typed language. */
function callUnread(edits: unknown, options: unknown): Refusal | null {
  if (!Array.isArray(edits)) return refuse(null, "edits_unread", "`edits` is a list of edits");
  const { author, now } = (options ?? {}) as Readonly<Record<string, unknown>>;
  if (typeof author !== "string") return refuse(null, "author_missing", "`author` is the name that the marks carry, or \"\" for none");
  const year = now instanceof Date ? now.getUTCFullYear() : now === undefined ? 2000 : Number.NaN;
  if (!(year >= 1900 && year <= 9999)) return refuse(null, "date_unread", "`now` is a Date, of a year from 1900 to 9999");
  return null;
}

/** The file read to be changed. One whose cross-reference viewers must mend first is written anew, whole, and gone on from. */
async function mended(file: Uint8Array, pagesOf: PagesOf): Promise<Opened> {
  const first = await opened(file, pagesOf);
  if (!first.ok || !first.read.doc.xref.repaired || first.read.model.signatures.length > 0) return first;
  const whole = await wholeOf(first.read.doc, first.read.model.formOwn);
  return whole === null ? first : opened(whole, pagesOf);
}

/** The other files that edits name, each opened for its objects alone, by the edit's place. One that does not open is left out. */
async function besideOf(edits: readonly unknown[]): Promise<Map<number, Read>> {
  const out = new Map<number, Read>();
  // Edits that name one file name one reading of it.
  const read = new Map<Uint8Array, Opened>();
  for (const [k, e] of edits.entries()) {
    const from = typeof e === "object" && e !== null && "back" in e && "from" in e ? e.from : null;
    if (!(from instanceof Uint8Array)) continue;
    const had = read.get(from) ?? (await opened(from, () => new Set()));
    read.set(from, had);
    if (had.ok) out.set(k, had.read);
  }
  return out;
}

/** The file with its signatures taken out, for an edit that they do not allow; null where it cannot be written so. */
async function withoutSignatures({ doc, model }: Read, pagesOf: PagesOf): Promise<Read | null> {
  const bytes = await unsigned(doc, model);
  const again = bytes === null ? null : await opened(bytes, pagesOf);
  return again?.ok === true ? again.read : null;
}

const SIGNATURES_OUT: Note = {
  code: "signature_broken",
  line: null,
  said: "The file was signed, and no signature holds for the file with these changes: they are taken out of it, and their fields are empty.",
};

/** The file given back is held open as what was just read of it: a next call goes on from it. */
function heldAs({ file, read }: Made): void {
  if (read.doc.bytes === file) void openFile(file).held("pdf objects", () => Promise.resolve({ ok: true as const, doc: read.doc, unlocked: false }));
}

interface Made {
  readonly file: Uint8Array;
  /** The file the edits make, read. */
  readonly read: Read;
  readonly refused: readonly Refusal[];
  /** What the edits of fields, marks and running lines did. */
  readonly applied: PdfApplied | null;
  /** The marks that are new, each with the edit that put it there. */
  readonly laid: ReadonlyMap<string, number>;
  /** What became of the pages, where they are other ones now. */
  readonly pages: PagesFacts | null;
  /** What somebody should know of the printed words and of what is blacked out. */
  readonly notes: readonly Note[];
  readonly blacked: Pick<BlackMade, "black" | "words" | "otherwise" | "besides">;
}

/** The edits made: first what stands on the pages, then what they print, then the pages themselves. */
async function written(file: Uint8Array, read: Read, asked: Asked, by: By): Promise<Made> {
  const marked = await onPages({ file, read, refused: [], applied: null, laid: new Map(), pages: null, notes: [], blacked: { black: [], words: [], otherwise: new Map(), besides: false } }, asked, by);
  if (marked.refused.length > 0) return marked;
  const on = asked.words.any ? { ...marked, ...(await wordsWritten(asGiven(marked.read), asked.words, by)) } : marked;
  if (on.refused.length > 0) return on;
  const paged = asked.pages === null ? on : await pagesMade(on, asked.pages, by);
  if (paged.refused.length > 0 || asked.black.asked.length === 0) return paged;
  const items = asked.pages?.items;
  const now = (page: number): number | null => {
    const at = items === undefined ? page : items.findIndex((i) => "own" in i && i.own === page);
    return at < 0 ? null : at;
  };
  const { file: black, read: last, refused, notes, ...blacked } = await blackedOut(paged.file, asGiven(paged.read), asked.black, now, paged.file === file);
  return { ...paged, file: black, read: last, refused, notes: [...paged.notes, ...notes], blacked };
}

async function pagesMade(on: Made, list: PageList, by: By): Promise<Made> {
  // Of the file with the pages as they are asked, those are read that were read of the one given, and the new ones.
  const { engine } = on.read;
  if (engine.only !== undefined) engine.only = readAfter(list, engine.only);
  const { op, attachments } = pagesOp(list, on.read);
  const turn = openTurn(asGiven(on.read), by, {}, attachments);
  const out = await turn.apply([op]);
  if (out.outcome !== "applied") return { ...on, refused: [refusalOf(null, out.reason, namesOf([]))] };
  return { ...on, ...(await turn.close()), pages: out.pages };
}

/** What a turn left, as a file that no turn has written to: a page list is the one write of its turn. */
const asGiven = (read: Read): Read => ({ ...read, draft: { ...read.draft, origin: null, live: [], notes: [], effect: null, facts: null, folded: null } });

async function onPages(none: Made, { ops, beside }: Asked, by: By): Promise<Made> {
  const { read } = none;
  if (ops.length === 0) return none;
  const turn = openTurn(read, by, beside);
  const out = await turn.apply(ops.map((o) => o.op));
  if (out.outcome === "applied") {
    const now = await turn.close();
    // The core numbers the operations in the order they were sent.
    const first = Math.min(...out.asked.map((a) => a.op as number));
    const laid = new Map((now.read.draft.facts?.noted ?? []).flatMap((n) => {
      const k = ops[(n.op as number) - first]?.k;
      return k === undefined ? [] : [[markName(n.ref), k] as const];
    }));
    return { ...none, ...now, applied: out, laid };
  }
  if (out.reason.code === "no_change") return none;
  const at = lineNamed(out.reason, ops.map(({ op }) => ({ field: op.op === "fill" ? op.field : null, note: "note" in op ? op.note : op.op === "reply" ? op.to : null, quote: null })));
  return { ...none, refused: [refusalOf(at === null ? (ops.length === 1 ? (ops[0]?.k ?? null) : null) : (ops[at]?.k ?? null), out.reason, namesOf(read.model.form?.fields ?? []))] };
}

/** What the call answers: what is different in the file it gives, each change with the edit that asked for it. */
function answer(file: Uint8Array, given: Read, before: readonly PdfLine[], made: Made, { of, joined, running, words, pages, black }: Asked, edits: Numbered, refused: readonly Refusal[]): PdfChanged {
  const after = made.file === file ? before : linesOf(made.read);
  const paired = pages === null && !words.any && black.asked.length === 0 ? asTheyWere(given.model.pages.length) : withBlack(pairPages(facesOf(given.doc, before), facesOf(made.read.doc, after)), given, made.read);
  /** The page of the file given that a page of the new one is, both from 1. */
  const givenPage = (page: number): number => {
    const item = pages?.items[page - 1];
    return item === undefined ? page : "own" in item ? item.own + 1 : 0;
  };
  const editOf = ([was, now]: Pair): number | undefined => {
    const out = was !== null && now === null ? pages?.gone.get(was.page - 1) : undefined;
    if (out !== undefined) return out;
    if (now !== null && (was === null || now.part === "pages")) {
      const item = pages?.items[now.page - 1];
      if (item !== undefined && (now.part === "pages" || !("own" in item))) return item.k;
      if (now.part === "words") return words.by(now, givenPage(now.page));
      return now.part === "running" ? running.by(now) : made.laid.get(now.line);
    }
    // A new line may be read as one with the line it stands under.
    if (was !== null && now?.part === "words" && !of.has(was.line)) return words.by(now, was.page);
    return was === null ? undefined : of.get(was.line);
  };
  const dark = new Telling(made.blacked.words.map((w) => w.words));
  const otherwise = new Map<number | null, number>(made.blacked.otherwise);
  const changes = changesOf(before, after, paired, made.file === file ? [] : aboutChanges(given, made.read)).map(({ change, pair }): PdfChange => {
    const edit = editOf(pair) ?? blackBy(change, pair, made.blacked, paired.was);
    const told = { ...change, ...(edit === undefined ? { followed: true as const } : { edit }) };
    if (edit === undefined || !black.asked.some((a) => a.k === edit)) return dark.any ? quiet(told, dark) : told;
    // What the pages have is counted where it is found.
    const others = change.part === "file" ? dark.otherwise(change.was ?? "") : 0;
    if (others > 0) otherwise.set(null, (otherwise.get(null) ?? 0) + others);
    return hidden(told, dark);
  });
  // New lines that stand together may be read as one, and are then one change. Words may have gone from the properties alone.
  const did = new Set([...words.fresh, ...made.blacked.words].map((f) => f.k));
  const idle = edits
    .filter(([k]) => !did.has(k) && !changes.some((c) => c.edit === (joined.get(k) ?? k)))
    .map(([k]): Note => ({ code: "nothing_to_change", line: null, said: `Edit ${k} changed nothing: ${pages === null || pages.gone.size === 0 ? "the file has already what it asks for" : "the file has already what it asks for, or what it is of is out with its page"}.` }));
  const same = changes.length === 0 && !made.blacked.besides;
  return {
    ok: true,
    format: "pdf",
    file: same ? file : made.file,
    changes,
    notes: [...idle, ...pastEdge(changes, after), ...(made.applied === null ? [] : fillNotes(made.applied, after, given.model)), ...made.notes, ...spellings(otherwise), ...(made.pages === null ? [] : pageNotes(made.pages))],
    refused,
    written: same ? "as_given" : starts(made.file, file) ? "added" : "whole",
  };
}

/** The words of the edits that do not stand on the pages made where each put them: in one line, or in those its words went on to. */
function lostWords(edits: Numbered, { of, joined }: Pick<Asked, "of" | "joined">, changes: readonly PdfChange[], before: readonly PdfLine[]): Refusal[] {
  const did = new Set(changes.flatMap((c) => c.edit ?? []));
  const told = linesBy(changes, (c) => (c.edit === undefined ? [] : [c.edit]), (c) => [c.now ?? "", ...(c.holds === null ? [] : [String(c.holds.value), c.holds.shown])]);
  return unsaid(
    // A line's look stands in braces before its words.
    edits.flatMap(([edit, e]) => {
      const by = joined.get(edit) ?? edit;
      // A field writes a day or a number in its own way.
      if (!did.has(by) || (typeof e === "object" && e !== null && "field" in e && "value" in e && /\d/u.test(String(e.value)))) return [];
      const together = new Lines([changes.flatMap((c) => (c.edit === by ? [c.now ?? ""] : [])).join(" ")]);
      const own = new Lines(before.flatMap((l) => (of.get(l.line) === edit ? [l.text] : [])));
      return [{ edit, said: broughtBy(e, (text) => ({ of: "", words: text.replace(/^\s*\{[^}]*\}/u, "") })), there: [...told(by), together, own] }];
    }),
  );
}

/** The edit that blacked out what a change is of: the one whose box it stands under, or whose words it says, or else the first. */
function blackBy(change: PdfChange, [was]: Pair, { black, words }: Made["blacked"], from: readonly (number | null)[]): number | undefined {
  if (black.length + words.length === 0 || change.was === null) return undefined;
  const told = words.find((s) => new Telling([s.words]).by(change.was ?? ""));
  if (was === null) return told?.k;
  const here = black.filter((b) => (from[b.page] ?? -1) === was.page - 1);
  const under = here.find(({ box: [x, y, w, h] }) => was.box !== null && x < was.box[0] + was.box[2] && was.box[0] < x + w && y < was.box[1] + was.box[3] && was.box[1] < y + h);
  if (under !== undefined || was.part === "pages") return (under ?? here[0])?.k;
  return change.kind !== "removed" && was.part === "words" ? undefined : (told ?? black[0] ?? words[0])?.k;
}

/** A change that another edit made, or that followed, without the words that went black in the same call. */
function quiet(change: PdfChange, words: Telling): PdfChange {
  const bare = (text: string | null): string | null => (text === null ? null : words.without(text));
  const value = (v: PdfHeld["value"]): PdfHeld["value"] => (typeof v === "string" ? words.without(v) : Array.isArray(v) ? v.map((x) => words.without(x)) : v);
  const held = (h: PdfHeld | null): PdfHeld | null => (h === null ? null : { value: value(h.value), shown: words.without(h.shown) });
  return { ...change, was: bare(change.was), now: bare(change.now), held: held(change.held), holds: held(change.holds) };
}

/** A change without what went black in it, "\u2026" in its place, so that an answer that is passed on does not say it. */
function hidden(change: PdfChange, words: Telling): PdfChange {
  const { part, was, now, held } = change;
  if (was === null) return change;
  if (part === "words" || part === "pages") return { ...change, was: words.without((wordEdits(was, now ?? "", false) ?? []).sort((a, b) => b.from - a.from).reduce((t, e) => (e.text === "" ? `${t.slice(0, e.from)}${/^\s/u.test(t.slice(e.from)) ? " " : ""}\u2026${/\s$/u.test(t.slice(e.from, e.to)) ? " " : ""}${t.slice(e.to)}` : t), was)) };
  // Of a field its value went, and of a mark what it said.
  const end = part === "marks" ? was.indexOf(": ") : held === null || held.shown === "" ? -1 : was.length - held.shown.length - 2;
  const none = (v: PdfHeld["value"]): PdfHeld["value"] => (typeof v === "string" ? "\u2026" : Array.isArray(v) ? v.map(() => "\u2026") : v);
  return { ...change, was: words.without(now === null && end >= 0 ? `${was.slice(0, end)}: \u2026` : was), held: held === null ? null : { value: none(held.value), shown: held.shown === "" ? "" : "\u2026" } };
}

/** A note for each page on which words went that were spelt otherwise than they were asked for, and for what the file says beside its pages. */
const spellings = (otherwise: ReadonlyMap<number | null, number>): Note[] =>
  [...otherwise].map(([page, n]) => ({
    code: "other_spelling",
    line: page === null ? null : pageName(page),
    said: `Of what went ${page === null ? "from the title, the bookmarks and the like" : `on page ${page}`}, ${placesOf(n)} had the words spelt otherwise than they were asked for, with other accents or with other blanks, as one name is often written in more than one way.`,
  }));

/** Marks that go on past the page they stand on, where nobody sees them. */
function pastEdge(changes: readonly PdfChange[], after: readonly PdfLine[]): Note[] {
  const pages = after.filter((l) => l.part === "pages");
  return changes.flatMap(({ part, kind, edit, line, page, box }): Note[] => {
    const on = page === null ? undefined : pages[page - 1];
    if ((part !== "marks" && part !== "running") || kind === "removed" || edit === undefined || box === null || on === undefined) return [];
    const [x, y, w, h] = box;
    if (x > -2 && y > -2 && x + w < on.width + 2 && y + h < on.height + 2) return [];
    return [{ code: "past_edge", line, said: `The ${part === "marks" ? "mark" : "line"} goes past the edge of page ${page}, which is ${Math.round(on.width)} points wide and ${Math.round(on.height)} high, and is cut off there.` }];
  });
}

/** What a fill leaves that somebody should know of. */
function fillNotes(a: PdfApplied, after: readonly PdfLine[], { form }: Read["model"]): Note[] {
  const names = new Map([...a.fields, ...a.computed, ...a.shared, ...a.notComputed].map((f) => [f.anchor, f.fullName] as const));
  const note = (code: string, anchor: (typeof a.fields)[number]["anchor"], said: (name: string) => string): Note => {
    const name = names.get(anchor) ?? "";
    return { code, line: after.find((l) => l.field === name)?.line ?? null, said: said(name) };
  };
  // The layer stays where it has scripts of its own, also when it has no place for a value.
  const placeless = a.secondLayer.state === "in_step" ? a.fields.filter((x) => !x.skipped && form?.fields.find((f) => f.anchor === x.anchor)?.xfaNode.kind !== "bound") : [];
  return [
    ...placeless.map((x) => note("form_layer_lacks", x.anchor, (n) => `The form keeps its values in a second layer (XFA) too, which has no place for that of "${n}": Acrobat and Reader draw that layer and do not show it, and every other viewer does.`)),
    ...a.cut.map((c) => note("value_cut", c.anchor, (n) => `"${n}" does not show the whole of its value: ${c.what}.`)),
    ...a.notComputed.map((c) => note("not_worked_out", c.anchor, (n) => `A script of the form works out "${n}" from what changed. No script is run here, so it stays "${c.shown.replace(/^"|"$/gu, "")}" until a viewer runs it.`)),
    ...(a.secondLayer.state === "taken_out"
      ? [{ code: "form_layer_taken_out", line: null, said: "The form kept its values in a second layer (XFA) too, which had no place for these: that layer is taken out, and every viewer shows the fields." }]
      : []),
  ];
}

// What a join may not bring over: words that `never` names, and what stands under the black of `now`, as the two other files
// still have it. The black says where that is and nothing of what it was. Whatever has one of these words stays out, and
// no text of the answer has them.
import { blackAreas, boxOn, picturesOf, Telling, markSign, tellsMark, userBox, wentBlack, wordsLeft, wordsOf, wordsUnder } from "@agentic-office/service/core/pdf/black";
import type { ObjectDoc } from "@agentic-office/service/core/pdf/objects";
import { pageTree } from "@agentic-office/service/core/pdf/read";
import type { Box } from "../types.ts";
import { wordEdits } from "@agentic-office/service/core/pdf/words";
import { aboutOf } from "./about.ts";
import type { State } from "./between.ts";
import { partsOf, type Pair } from "./compare.ts";
import { saidInMark } from "./counted.ts";
import { linesOf, markName, saidBy } from "./lines.ts";
import { opened } from "./open.ts";
import type { PagesPaired } from "./same-pages.ts";
import type { PdfChange, PdfHeld, PdfLine, PdfMark, PdfWords } from "./types.ts";

type Area = ReturnType<typeof userBox>;
/** So many words of a longer text one after another are taken from it, and three where they are long ones. */
const [TAKEN, LONG] = [4, 15];

/** What a text that went black is known by: all of it where it is short, its names and figures, and any four words of it together. */
function signsOf(text: string): string[] {
  const words = wordsOf(text);
  const parts = (n: number, least: number): string[] => words.flatMap((_, i) => (i + n <= words.length && words.slice(i, i + n).join("").length >= least ? [words.slice(i, i + n).join(" ")] : []));
  const names = [...text.matchAll(/[\p{Lu}\p{N}][\p{L}\p{N}]*(?:[\s.,'\u2019-]+[\p{Lu}\p{N}][\p{L}\p{N}]*)+|\p{Lu}[\p{L}\p{M}]{3,}|\p{N}{3,}/gu)].map((m) => m[0]);
  const alone = text.match(/\p{Lu}[\p{L}\p{M}]{3,}|\p{N}{3,}/gu) ?? [];
  return [...(words.length <= TAKEN ? [text] : [...parts(TAKEN, 0), ...parts(TAKEN - 1, LONG)]), ...names, ...alone];
}

export class Barred {
  private readonly words: Telling;
  /** Those of them that `never` names. */
  private readonly never: Telling;
  /** Those of them that are looked for in the bytes too, where one short word is too often something else. */
  private readonly sure: readonly string[];
  /** Where the pages of `base` are black in `now`; those of `theirs`; and those of them where `base` has no words, as it was black before. */
  private readonly black: { readonly base: Covered; readonly theirs: Covered; readonly before: Covered };
  /** What `now` lists as gone black beside its pages. */
  private readonly went: ReadonlySet<number | string>;
  /** Pictures of `base` and of `theirs` that are black in part in `now`, by their bytes. */
  private readonly pictures: ReadonlySet<string>;
  private readonly theirs: State;
  /** Printed lines that `theirs` words otherwise than `base`. */
  private readonly reworded: ReadonlySet<PdfWords>;
  private readonly pages = new Map<number, Promise<boolean>>();
  private constructor(never: readonly string[], signs: readonly string[], black: Barred["black"], went: ReadonlySet<number | string>, pictures: ReadonlySet<string>, theirs: State, reworded: ReadonlySet<PdfWords>) {
    this.never = new Telling(never);
    [this.words, this.sure, this.black, this.went, this.pictures, this.theirs, this.reworded] = [new Telling([...never, ...signs]), [...never, ...signs.filter((s) => wordsOf(s).length > 1)], black, went, pictures, theirs, reworded];
  }

  /** `never`: words that a caller names. `did` and `mine`: the pages of `theirs` and of `now` as `base` has them, and `pairs`, the lines of `theirs`; null where nothing is known of them. */
  static async of(never: readonly string[], { base, theirs, now }: Readonly<Record<"base" | "theirs" | "now", State>>, pages: { readonly did: PagesPaired; readonly mine: PagesPaired; readonly pairs: readonly Pair[] } | null): Promise<Barred> {
    const ofBase = pages === null ? new Map<number, readonly Area[]>() : blackOf(now, pages.mine);
    const ofTheirs = (areas: ReadonlyMap<number, readonly Area[]>): Map<number, readonly Area[]> => new Map((pages?.did.was ?? []).flatMap((i, t) => (i !== null && areas.has(i) ? [[t, areas.get(i) ?? []] as const] : [])));
    const [ofIts, had] = [new Covered(base, ofBase), await wordsUnder(base.read.doc, base.read.engine, ofBase)];
    const before = ofTheirs(had.bare);
    const black = { base: ofIts, theirs: new Covered(theirs, ofTheirs(ofBase)), before: new Covered(theirs, before) };
    const under = [...had.words, ...(await wordsUnder(theirs.read.doc, theirs.read.engine, before)).words, ...black.base.held(), ...black.before.held()];
    // Where `base` was black before, a line of `theirs` may have been worded otherwise too, so that its words stand elsewhere:
    // what it has between the words that the black stands between is what was under it.
    const blacked = new Covered(base, had.bare);
    for (const [was, is] of pages?.pairs ?? []) {
      if (is?.part !== "words") continue;
      if (was?.part === "words") under.push(...blacked.between(was, is.text));
      else if (black.before.under(is) > 0) under.push(is.text);
    }
    const reworded = new Set((pages?.pairs ?? []).flatMap(([was, is]) => (is?.part === "words" && was?.text !== is.text ? [is] : [])));
    const went = pages === null ? new Set<number | string>() : wentBlack(now.read.doc);
    under.push(...listedIn(went, [base, theirs], now));
    // What a line of `now` still says is no secret of it.
    const signs = [...new Set(under.flatMap(signsOf))];
    const all = new Telling(signs);
    const open = new Set(signs.length === 0 ? [] : now.lines.flatMap((l) => all.those(saidBy(l), true)));
    return new Barred(never, signs.filter((s) => !open.has(s)), black, went, ofIts.pictures().union(black.theirs.pictures()), theirs, reworded);
  }

  /**
   * The edits by whose changes the words stand in a file all the same, by one or by two printed lines together; null for a
   * change that no edit named.
   */
  through(changes: readonly PdfChange[]): (number | null)[] {
    const said = (c: PdfChange, text: string | null): string => (text === null || c.part === "pages" ? "" : c.part === "marks" ? saidInMark(text) : text);
    const says = (all: readonly PdfChange[]): boolean => this.says(all.map((c) => said(c, c.now)).join("\n")) && !this.says(all.map((c) => said(c, c.was)).join("\n"));
    const alone = changes.filter((c) => says([c]));
    const printed = [...Map.groupBy(changes.filter((c) => c.part === "words" && c.now !== null), (c) => c.page).values()];
    return (alone.length > 0 ? alone : printed.filter(says).flat()).map((c) => c.edit ?? null);
  }

  /** The same for words that the end of a page and the beginning of the next say together in the file made, of which one may be as it was. */
  async over(file: Uint8Array, changes: readonly PdfChange[]): Promise<(number | null)[]> {
    const worded = new Map(changes.flatMap((c) => (c.part === "words" && c.now !== null && c.page !== null ? [[`${c.page} ${c.now}`, c] as const] : [])));
    if (!this.words.any || worded.size === 0) return [];
    const near = new Set([...worded.values()].flatMap((c) => [-2, -1, 0].map((n) => (c.page ?? 0) + n).filter((p) => p >= 0)));
    const made = await opened(file, () => near);
    // What cannot be read again brings nothing over.
    return !made.ok ? changes.map((c) => c.edit ?? null) : endsOf(linesOf(made.read)).flatMap((both) => {
      const own = both.map((l) => worded.get(`${l.page} ${l.text}`));
      const before = both.map((l, k) => (own[k] === undefined ? l.text : (own[k].was ?? ""))).join("\n");
      return this.says(both.map((l) => l.text).join("\n")) && !this.says(before) ? own.flatMap((c) => (c === undefined ? [] : [c.edit ?? null])) : [];
    });
  }

  /** Whether a file made of `now` has any of the words anywhere in its bytes that `now` has not there. */
  left(file: ObjectDoc, now: ObjectDoc): boolean {
    return wordsLeft(file, this.sure, now).length > 0;
  }

  /** Whether a text has any of the words. */
  says(text: string): boolean {
    return this.words.all(text);
  }

  /** In how many places a text has words that `never` names, with other accents. */
  otherwise(text: string): number {
    return this.never.otherwise(text);
  }

  /** Whether a text has any of the words that another has not. */
  adds(text: string, to: string): boolean {
    const had = this.words.those(to);
    return this.words.those(text).some((w) => !had.includes(w));
  }

  /** A text with "\u2026" for the words. */
  bare(text: string): string {
    return this.words.without(text);
  }

  /** Whether a page of `theirs` prints what one of `base` does but for the words, however either is read as lines. */
  same(was: readonly PdfLine[], now: readonly PdfLine[]): boolean {
    const said = (lines: readonly PdfLine[]): string => lines.flatMap((l) => (l.part === "words" ? (this.bare(l.text).match(/[\p{L}\p{N}]+/gu) ?? []) : [])).sort().join(" ");
    return said(was) === said(now);
  }

  /** Whether a line of `base` is black in `now`, or a part of it. */
  cuts(was: PdfLine): boolean {
    return this.black.base.under(was) > 0;
  }

  /** What a field holds, the same way. */
  held(h: PdfHeld | null): PdfHeld | null {
    if (h === null) return null;
    const { value, shown } = h;
    return { value: typeof value === "string" ? this.bare(value) : Array.isArray(value) ? value.map((v: string) => this.bare(v)) : value, shown: this.bare(shown) };
  }

  /** Whether what a line of `base` is in `theirs` may not come over: it has the words, stood where `now` is black, or marks what is black there. */
  line(was: PdfLine | null, is: PdfLine): boolean {
    return (is.part === "marks" && isListed(this.went, is)) || (was !== null && this.black.base.covers(was)) || this.black.before.covers(is) || (is.part === "marks" && this.marks(is)) || this.says(saidBy(is)) || this.carries(is);
  }

  /** Whether a highlight of `theirs` lies on what is black in `now`: by its words, or by its place where the line under it is worded as it was. */
  private marks(l: PdfMark): boolean {
    const [on, left] = [l.on ?? "", this.bare(l.on ?? "")].map((t) => (t.match(/[\p{L}\p{N}]/gu) ?? []).length) as [number, number];
    if (l.boxes.length === 0 || (this.says(l.on ?? "") && left <= on / 2)) return l.boxes.length > 0;
    return this.black.theirs.covers(l) && ![...this.reworded].some((w) => w.page === l.page && w.boxes.some((b) => l.boxes.some((m) => meets(b, m))));
  }

  /** Whether anything on a page of `theirs`, from 1, says the words, seen or not: it comes over whole or not at all. */
  page(page: number): Promise<boolean> {
    const had = this.pages.get(page) ?? this.pageSays(page);
    this.pages.set(page, had);
    return had;
  }

  private async pageSays(page: number): Promise<boolean> {
    const { read, lines } = this.theirs;
    const node = this.pictures.size === 0 ? undefined : pageTree(read.doc)[page - 1];
    if (node !== undefined && !picturesOf(read.doc, node).isDisjointFrom(this.pictures)) return true;
    if (!this.words.any) return false;
    const on = lines.filter((l) => l.page === page && l.part !== "pages");
    if (this.says(on.map((l) => `${l.text}\n${saidBy(l)}`).join("\n")) || on.some((l) => this.carries(l)) || endsOf(this.theirs.lines, [page - 1, page]).some(([last, next]) => this.says(`${last.text}\n${next.text}`))) return true;
    const doc = await read.engine.open(read.doc.plain, OPEN_MS);
    if ("refused" in doc) return true;
    try {
      return this.says((await doc.chars(page - 1)).map((c) => c.ch).join(""));
    } finally {
      doc.close();
    }
  }

  /** Whether a mark of `theirs` has the words where its line does not: in its drawing, or in what a viewer keeps with it. */
  private carries(l: PdfLine): boolean {
    const { doc, model } = this.theirs.read;
    return this.words.any && l.part === "marks" && model.notes.some((n) => markName(n.ref) === l.line && tellsMark(doc, n.ref, this.words));
  }
}

/**
 * What may be the end of a page's text with what may be the beginning of the next one's: the last lines and the first, as
 * a page has a foot and a head, and any line that has more to say with any that may go on from it. `from`: the pages,
 * from 1, that are looked at; all where it is not given.
 */
function endsOf(lines: readonly PdfLine[], from?: readonly number[]): (readonly [PdfWords, PdfWords])[] {
  const byPage = Map.groupBy(lines.filter((l) => l.part === "words"), (l) => l.page);
  const isOpen = (l: PdfWords): boolean => /\S\s+\S*[\p{L}\p{M}\p{N}\u00ad\u2010-]$/u.test(l.text);
  return (from ?? [...byPage.keys()]).flatMap((page) => {
    const [own, next] = [byPage.get(page) ?? [], byPage.get(page + 1) ?? []];
    return own.flatMap((last, k) => next.flatMap((first, n) => ((k >= own.length - 2 && n < 2) || (isOpen(last) && /\s/u.test(first.text)) ? [[last, first] as const] : [])));
  });
}

/** Where pages of `base`, by their place from 0, are black in `now`, in the page's own measure. */
function blackOf(now: State, mine: PagesPaired): Map<number, readonly Area[]> {
  return new Map(pageTree(now.read.doc).flatMap((node, j) => {
    const [i, page] = [mine.was[j] ?? null, now.read.model.pages[j]];
    // Black that another program drew is known by what it took the place of.
    const drawn = page === undefined ? [] : (mine.black?.get(j) ?? []).map((b) => userBox(page, rectOf(b)));
    const black = [...blackAreas(now.read.doc, node), ...drawn];
    return i === null || black.length === 0 ? [] : [[i, black] as const];
  }));
}

const meets = (a: Box, b: Box): boolean => Math.min(a[0] + a[2], b[0] + b[2]) - Math.max(a[0], b[0]) > 0.5 && Math.min(a[1] + a[3], b[1] + b[3]) - Math.max(a[1], b[1]) > 0.5;

/** What went black where no page shows it, as other states of the file still have it: `now` lists which marks, fields and properties it was. */
function listedIn(went: ReadonlySet<number | string>, states: readonly State[], now: State): string[] {
  if (went.size === 0) return [];
  const filled = new Set(now.lines.flatMap((l) => (l.part === "fields" && l.value !== null && l.value !== false ? [l.field] : [])));
  const still = new Set(aboutOf(now.read));
  return states.flatMap((s) => [
    ...s.lines.flatMap((l) => (isListed(went, l) && !(l.part === "fields" && filled.has(l.field)) ? heldIn(l) : [])),
    ...aboutOf(s.read).flatMap((text) => {
      const [name = "", said = ""] = [text.slice(0, text.indexOf(": ")), text.slice(text.indexOf(": ") + 2)];
      return !still.has(text) && (name === "bookmark" || went.has(name.replace(/^./u, (c) => c.toUpperCase()))) ? [said] : [];
    }),
  ]);
}

/** Whether a mark or a field is among those that went black. */
const isListed = (went: ReadonlySet<number | string>, l: PdfLine): boolean => (l.part === "marks" || l.part === "fields") && (went.has(Number(l.line.slice(1))) || (l.part === "marks" && l.id !== null && went.has(markSign(l.id))));

const OPEN_MS = 20_000;
const rectOf = ([x, y, w, h]: Box): { x0: number; top: number; x1: number; bottom: number } => ({ x0: x, top: y, x1: x + w, bottom: y + h });

const countOf = (text: string): number => text.match(/\S+/gu)?.length ?? 0;

/** How large the part is that two areas have in common. */
const common = (a: Area, b: Area): number => Math.max(0, Math.min(a[2], b[2]) - Math.max(a[0], b[0])) * Math.max(0, Math.min(a[3], b[3]) - Math.max(a[1], b[1]));

/** What a field or a mark held that went black: a text for each of its lines. Who wrote it is no part of that. */
const heldIn = (l: PdfLine): string[] => (l.part === "marks" ? l.words : saidBy(l)).split(/\r\n?|\n/u).filter((t) => t.trim() !== "");

/** The lines of a state of the file that stand where `now` is black. */
class Covered {
  private readonly state: State;
  private readonly areas: ReadonlyMap<number, readonly Area[]>;
  constructor(state: State, areas: ReadonlyMap<number, readonly Area[]>) {
    [this.state, this.areas] = [state, areas];
  }

  /** Whether half of a line or more is under the black. */
  covers(l: PdfLine): boolean {
    return this.under(l) >= 0.5;
  }

  /** How much of a line is, from 0 to 1. */
  under(l: PdfLine): number {
    const [page, areas] = [this.state.read.model.pages[l.page - 1], this.areas.get(l.page - 1) ?? []];
    if (page === undefined || areas.length === 0 || l.box === null) return 0;
    const own = ((l.part === "words" || l.part === "marks") && l.boxes.length > 0 ? l.boxes : [l.box]).map((b) => userBox(page, rectOf(b)));
    const under = own.map((b) => Math.max(...areas.map((a) => common(a, b))));
    return under.reduce((n, x) => n + x, 0) / Math.max(0.01, own.reduce((n, b) => n + common(b, b), 0));
  }

  /** Of a printed line that is worded `now` in another state, what that has where the black stands, with what is changed beside it. */
  between(l: PdfWords, now: string): string[] {
    let count = 0;
    const gaps = partsOf(l).flatMap((p) => {
      const own = this.gaps(p).map((g) => g + count);
      count += countOf(p.text);
      return own;
    });
    if (gaps.length === 0) return [];
    return (wordEdits(l.text, now, false) ?? []).flatMap((e) => {
      const from = countOf(l.text.slice(0, e.from));
      const to = from + countOf(l.text.slice(e.from, e.to));
      return gaps.some((g) => g >= from && g <= to) && e.text.trim() !== "" ? [e.text.trim()] : [];
    });
  }

  /** After how many of its words black stands in a printed line, or at an end of it. */
  private gaps(l: PdfWords): number[] {
    const [page, node, areas] = [this.state.read.model.pages[l.page - 1], pageTree(this.state.read.doc)[l.page - 1], this.areas.get(l.page - 1) ?? []];
    if (page === undefined || node === undefined || areas.length === 0) return [];
    const black = areas.map((a) => boxOn(node, a));
    let count = l.text.startsWith("# ") ? 1 : 0;
    return l.boxes.flatMap((b) => {
      const line = page.lines.find((x) => Math.abs(x.rect.x0 - b[0]) < 0.1 && Math.abs(x.rect.top - b[1]) < 0.1);
      if (line === undefined) return [];
      const { rect, spans } = line;
      const height = rect.bottom - rect.top;
      // Each unit of its text with the middle of its letter.
      const units = spans.flatMap((s) => [...Array(s.text.length).keys()].map((i) => ({ ch: s.text[i] ?? "", x: ((s.xs[2 * i] ?? 0) + (s.xs[2 * i + 1] ?? 0)) / 2 })));
      const on = black.filter((r) => Math.min(r.bottom, rect.bottom) - Math.max(r.top, rect.top) > height / 2 && r.x1 > rect.x0 - 2 * height && r.x0 < rect.x1 + 2 * height);
      const own = on.map((r) => count + countOf(units.filter((u) => u.x < (r.x0 + r.x1) / 2).map((u) => u.ch).join("")));
      count += countOf(line.text);
      return own;
    });
  }

  /** The pictures on pages where the black lies on one. */
  pictures(): Set<string> {
    const { doc, model } = this.state.read;
    const nodes = pageTree(doc);
    return new Set([...this.areas].flatMap(([i, areas]) => {
      const [page, node] = [model.pages[i], nodes[i]];
      const on = page !== undefined && page.images.some((m) => areas.some((a) => common(a, userBox(page, m.rect)) > 0));
      return on && node !== undefined ? [...picturesOf(doc, node)] : [];
    }));
  }

  /** What the fields and the marks under it held. */
  held(): string[] {
    return this.state.lines.flatMap((l) => ((l.part === "fields" || l.part === "marks") && this.covers(l) ? heldIn(l) : []));
  }
}

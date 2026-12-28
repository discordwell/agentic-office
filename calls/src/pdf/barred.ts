// What a join may not bring over: words that `never` names, and what stands under the black of `now`, as the two other files
// still have it. The black says where that is and nothing of what it was. Whatever has one of these words stays out, and
// no text of the answer has them.
import { blackAreas, Telling, tellsMark, userBox, wordsLeft, wordsOf, wordsUnder } from "@agentic-office/service/core/pdf/black";
import type { ObjectDoc } from "@agentic-office/service/core/pdf/objects";
import { pageTree } from "@agentic-office/service/core/pdf/read";
import type { Box } from "../types.ts";
import type { State } from "./between.ts";
import { markName } from "./lines.ts";
import type { PagesPaired } from "./same-pages.ts";
import type { PdfChange, PdfHeld, PdfLine } from "./types.ts";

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
  /** Those of them that are looked for in the bytes too, where one short word is too often something else. */
  private readonly sure: readonly string[];
  /** Where the pages of `base` are black in `now`; and those of `theirs`, where `base` has no words there, as it was black before. */
  private readonly black: { readonly base: Covered; readonly theirs: Covered };
  private readonly theirs: State;
  private readonly pages = new Map<number, Promise<boolean>>();
  private constructor(never: readonly string[], signs: readonly string[], black: Barred["black"], theirs: State) {
    [this.words, this.sure, this.black, this.theirs] = [new Telling([...never, ...signs]), [...never, ...signs.filter((s) => wordsOf(s).length > 1)], black, theirs];
  }

  /** `never`: words that a caller names. `did` and `mine`: the pages of `theirs` and of `now` as `base` has them, or null where nothing is known of them. */
  static async of(never: readonly string[], { base, theirs, now }: Readonly<Record<"base" | "theirs" | "now", State>>, pages: { readonly did: PagesPaired; readonly mine: PagesPaired } | null): Promise<Barred> {
    const nodes = pages === null ? [] : pageTree(now.read.doc);
    const ofBase = new Map(nodes.flatMap((node, j) => {
      const [i, page] = [pages?.mine.was[j] ?? null, now.read.model.pages[j]];
      // Black that another program drew is known by what it took the place of.
      const drawn = page === undefined ? [] : (pages?.mine.black?.get(j) ?? []).map((b) => userBox(page, rectOf(b)));
      const black = [...blackAreas(now.read.doc, node), ...drawn];
      return i === null || black.length === 0 ? [] : [[i, black] as const];
    }));
    const ofTheirs = (areas: ReadonlyMap<number, readonly Area[]>): Map<number, readonly Area[]> => new Map((pages?.did.was ?? []).flatMap((i, t) => (i !== null && areas.has(i) ? [[t, areas.get(i) ?? []] as const] : [])));
    const [ofIts, had] = [new Covered(base, ofBase), await wordsUnder(base.read.doc, base.read.engine, ofBase)];
    const before = ofTheirs(had.bare);
    const black = { base: ofIts, theirs: new Covered(theirs, before) };
    const under = [...had.words, ...(await wordsUnder(theirs.read.doc, theirs.read.engine, before)).words, ...black.base.held(), ...black.theirs.held()];
    // What a line of `now` still says is no secret of it.
    const signs = [...new Set(under.flatMap(signsOf))];
    const all = new Telling(signs);
    const open = new Set(signs.length === 0 ? [] : now.lines.flatMap((l) => all.those(saidBy(l), true)));
    return new Barred(never, signs.filter((s) => !open.has(s)), black, theirs);
  }

  /**
   * The edits by whose changes the words stand in a file all the same, by one or by two printed lines together; null for a
   * change that no edit named.
   */
  through(changes: readonly PdfChange[]): (number | null)[] {
    const said = (c: PdfChange, text: string | null): string => (text === null || c.part === "pages" ? "" : c.part === "marks" ? text.slice(text.indexOf(": ") + 1) : text);
    const says = (all: readonly PdfChange[]): boolean => this.says(all.map((c) => said(c, c.now)).join("\n")) && !this.says(all.map((c) => said(c, c.was)).join("\n"));
    const alone = changes.filter((c) => says([c]));
    const printed = [...Map.groupBy(changes.filter((c) => c.part === "words" && c.now !== null), (c) => c.page).values()];
    return (alone.length > 0 ? alone : printed.filter(says).flat()).map((c) => c.edit ?? null);
  }

  /** Whether a file made of `now` has any of the words anywhere in its bytes that `now` has not there. */
  left(file: ObjectDoc, now: ObjectDoc): boolean {
    return wordsLeft(file, this.sure, now).length > 0;
  }

  /** Whether a text has any of the words. */
  says(text: string): boolean {
    return this.words.all(text);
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

  /** Whether what a line of `base` is in `theirs` may not come over: it has the words, or stood where `now` is black. */
  line(was: PdfLine | null, is: PdfLine): boolean {
    return (was !== null && this.black.base.covers(was)) || this.black.theirs.covers(is) || this.says(saidBy(is)) || this.carries(is);
  }

  /** Whether anything on a page of `theirs`, from 1, says the words, seen or not: it comes over whole or not at all. */
  page(page: number): Promise<boolean> {
    const had = this.pages.get(page) ?? this.pageSays(page);
    this.pages.set(page, had);
    return had;
  }

  private async pageSays(page: number): Promise<boolean> {
    if (!this.words.any) return false;
    const { read, lines } = this.theirs;
    const on = lines.filter((l) => l.page === page && l.part !== "pages");
    if (this.says(on.map((l) => `${l.text}\n${saidBy(l)}`).join("\n")) || on.some((l) => this.carries(l))) return true;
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

const OPEN_MS = 20_000;
const rectOf = ([x, y, w, h]: Box): { x0: number; top: number; x1: number; bottom: number } => ({ x0: x, top: y, x1: x + w, bottom: y + h });

/** What somebody said in a line: a field's value and not its choices, a mark's words and its author. */
export function saidBy(l: PdfLine): string {
  if (l.part === "fields") return [l.value ?? "", l.shown].flat().map(String).join("\n");
  if (l.part === "marks") return `${l.words}\n${l.author ?? ""}`;
  return l.part === "pages" ? "" : l.text;
}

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
    const size = ([x0, y0, x1, y1]: Area): number => Math.max(0, x1 - x0) * Math.max(0, y1 - y0);
    const own = (l.part === "words" ? l.boxes : [l.box]).map((b) => userBox(page, rectOf(b)));
    const under = own.map((b) => Math.max(...areas.map((a) => size([Math.max(a[0], b[0]), Math.max(a[1], b[1]), Math.min(a[2], b[2]), Math.min(a[3], b[3])]))));
    return under.reduce((n, x) => n + x, 0) / Math.max(0.01, own.reduce((n, b) => n + size(b), 0));
  }

  /** What the fields and the marks under it held. */
  held(): string[] {
    return this.state.lines.flatMap((l) => ((l.part === "fields" || l.part === "marks") && this.covers(l) ? saidBy(l).split("\n") : [])).filter((t) => t.trim() !== "");
  }
}

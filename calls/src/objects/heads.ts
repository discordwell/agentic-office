// What each section is given of headers and footers for all the edits of a call that ask for some, worked out from what
// the file has before any is written. A header or footer for some pages leaves what every other page shows as it was: a
// section after them that showed the same takes it as its own first, and the first or even pages that part from the
// others get a copy of what they showed of the other kind. Such a copy gives way to an edit that asks for words there.
import { evenAndOddPages, firstPageSections, mainDocumentPart, namedPart, partsAt, related, relationshipsOf, sectionProps } from "@agentic-office/service/core";
import type { NewStory } from "@agentic-office/types";
import type { Layout } from "../layout.ts";
import type { Asked } from "./asked.ts";
import { Unwritten } from "./draft.ts";
import type { HeadPages } from "./types.ts";

export type AskedHead = Extract<Asked, { k: "head" }>;
type Which = NewStory["which"];
type Key = `${Which} ${HeadPages}`;
const OTHER: Readonly<Record<Which, Which>> = { header: "footer", footer: "header" };
const KINDS: Readonly<Record<string, HeadPages>> = { default: "all", first: "first", even: "even" };

/** A header or footer a section is given: the words of an edit, or a copy of what those pages show in the file. */
export interface Given {
  readonly which: Which;
  readonly pages: HeadPages;
  readonly words: AskedHead | null;
  /** The edit it comes from. */
  readonly edit: number;
}

/** Whether an edit asks for the words there, which no other may: a copy shows some that were asked elsewhere, or none. */
const isAsked = (g: Given): boolean => g.words !== null && g.words.edit === g.edit;

const nameOf = ({ which, pages }: AskedHead): string => `${pages === "all" ? "" : `${pages}-page `}${which}`;

/** The line of the file that has section `k`'s own header or footer of this kind. */
function lineOf({ lines }: Layout, a: AskedHead, k: number): string | undefined {
  const tag = new RegExp(`^\\[sections? (?:\\d+, )*${k}(?:, \\d+)* · [^\\]]*\\b${nameOf(a)}\\b`, "u");
  return lines.find((l) => l.part === a.which && tag.test(l.text))?.line;
}

const namedTwice = (a: AskedHead, where: string): Unwritten =>
  new Unwritten({ edit: a.edit, code: "head_named_twice", said: `Another edit gives ${where} its ${nameOf(a)} already.` });

class Plan {
  /** Which each section names as its own in the file, by its place from 0, drawn or not. */
  readonly #own: readonly ReadonlySet<string>[];
  /** The sections, from 1, whose first page is apart. */
  readonly #first: Set<number>;
  #even: boolean;
  /** What each section is given, by its place from 1. */
  readonly gives: readonly Map<Key, Given>[];
  readonly #layout: Layout;

  constructor(layout: Layout) {
    this.#layout = layout;
    const main = mainDocumentPart(layout.doc);
    const [n, rels] = [namedPart(layout.doc, main), relationshipsOf(layout.doc, main)];
    this.#own = (n === null ? [] : sectionProps(n)).map(
      (sect) =>
        new Set(
          [...partsAt(n as NonNullable<typeof n>, rels, sect).own].map((key) => {
            const [which, kind = ""] = key.split(" ");
            return `${which === "hdr" ? "header" : "footer"} ${KINDS[kind] ?? "all"}`;
          }),
        ),
    );
    this.gives = this.#own.map(() => new Map<Key, Given>());
    this.#first = new Set(n === null ? [] : firstPageSections(n));
    this.#even = evenAndOddPages(namedPart(layout.doc, related(rels, "settings")));
  }

  #given(k: number, key: Key): Given | undefined {
    return this.gives[k - 1]?.get(key);
  }
  /** Whether section `k` draws one for these pages apart. */
  #drawn(k: number, pages: HeadPages): boolean {
    return pages === "first" ? this.#first.has(k) : pages === "even" ? this.#even : true;
  }
  #has(k: number, key: Key): boolean {
    return this.#own[k - 1]?.has(key) === true || this.#given(k, key) !== undefined;
  }
  /** The section, `k` or the nearest before it, whose own these pages of `k` show; null for none. */
  #from(k: number, key: Key): number | null {
    for (let j = k; j > 0; j--) if (this.#has(j, key)) return j;
    return null;
  }

  /** What section `k`'s pages of this kind show so far: the words of an edit, or what they show in the file. */
  #kept(k: number, which: Which, pages: HeadPages, edit: number): Given {
    const key: Key = `${which} ${this.#drawn(k, pages) ? pages : "all"}`;
    return { which, pages, words: this.#given(this.#from(k, key) ?? 0, key)?.words ?? null, edit };
  }

  add(a: AskedHead): void {
    const { which, pages, edit } = a;
    const [at, key]: [number, Key] = [a.section ?? 1, `${which} ${pages}`];
    const had = this.#given(at, key);
    if (had !== undefined && isAsked(had) && had.words?.section === a.section) throw namedTwice(a, `section ${at}`);
    if (had === undefined && this.#drawn(at, pages) && this.#has(at, key)) throw new Unwritten({ edit, code: "head_exists", said: this.#existsSaid(a, at) });
    const turnsOn = !this.#drawn(at, pages);
    const whole = a.section === undefined && pages !== "first";
    const gives: (readonly [number, Given])[] = [];
    const words = (k: number): void => void gives.push([k, { which, pages, words: a, edit }]);
    const kept = (k: number, w: Which): void => void gives.push([k, this.#kept(k, w, pages, edit)]);
    if (pages === "even" && turnsOn) {
      // Odd and even pages part in the whole file at once, and a section shows the one before's of each: each section
      // whose even pages would then show anything but what they show now has theirs written.
      for (let k = 1; k <= this.gives.length; k++)
        for (const w of [which, OTHER[which]]) {
          const own = this.#has(k, `${w} all`) || this.#has(k, `${w} even`);
          if (w === which && (whole ? k === 1 || own : k === at)) words(k);
          else if (own || (w === which && !whole && k === at + 1)) kept(k, w);
        }
    } else {
      words(at);
      const copied = (g: Given | undefined): boolean => g !== undefined && !isAsked(g);
      if (whole) for (const [k, g] of this.gives.entries()) if (copied(g.get(key))) words(k + 1);
      // With a first page apart, the section draws one of the other kind there too, an old one or none.
      const beside = turnsOn && (this.#from(at, `${OTHER[which]} all`) !== null || this.#from(at, `${OTHER[which]} ${pages}`) !== null);
      if (beside) kept(at, OTHER[which]);
      for (const w of whole ? [] : beside ? [which, OTHER[which]] : [which]) {
        // The next section that draws one apart, if it shows that of a section before: those after it show what it does.
        for (let k = at + 1; k <= this.gives.length && !this.#has(k, `${w} ${pages}`); k++)
          if (this.#drawn(k, pages)) {
            kept(k, w);
            break;
          }
      }
    }
    for (const [k, g] of gives) this.gives[k - 1]?.set(`${g.which} ${g.pages}`, g);
    if (pages === "first") this.#first.add(at);
    if (pages === "even") this.#even = true;
  }

  #existsSaid(a: AskedHead, at: number): string {
    const line = lineOf(this.#layout, a, at);
    const how = line === undefined ? "change its lines" : `change its line ${line} with { line, text }`;
    return `Section ${at} has a ${nameOf(a)} already: ${how}${this.#own.length > 1 ? ", or name another `section`" : ""}.`;
  }
}

const RANK: Readonly<Record<HeadPages, number>> = { all: 0, even: 1, first: 2 };

/** What each section is given, by its place from 0, those with words first. The order of the edits makes no difference. */
export function headsGiven(layout: Layout, asked: readonly AskedHead[]): readonly (readonly Given[])[] {
  const plan = new Plan(layout);
  // Those of all pages first, as the first and the even ones part from what those show; the whole file's before a section's.
  for (const a of asked.toSorted((x, y) => RANK[x.pages] - RANK[y.pages] || Number(x.section !== undefined) - Number(y.section !== undefined))) plan.add(a);
  const unshown = asked.find((a) => !plan.gives.some((g) => [...g.values()].some((x) => x.words === a)));
  if (unshown !== undefined) throw namedTwice(unshown, "each section");
  return plan.gives.map((g) => [...g.values()].toSorted((x, y) => Number(x.words === null) - Number(y.words === null)));
}

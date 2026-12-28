// Pages, their heads and feet, and new sections, as the engine's set_section and its section break write them. A header
// or footer made for some pages alone leaves what every other page shows as it was: a section after it that showed the
// section before's takes that as its own first, and the first or even pages that get one of a kind get a copy of what
// they showed of the other.
import {
  evenAndOddPages,
  firstPageSections,
  mainDocumentPart,
  namedPart,
  partsAt,
  related,
  relationshipsOf,
  sectionProps,
  storedPages,
} from "@agentic-office/service/core";
import { PAPERS, typedLines, type TypedLines } from "@agentic-office/service/folder";
import type { AnchorId, DocOp, NewBlock, NewStory, PageSetup, SetSection } from "@agentic-office/types";
import { sectionsOf } from "../file.ts";
import type { Laid, Layout } from "../layout.ts";
import type { Asked } from "./asked.ts";
import { Unwritten, type Draft } from "./draft.ts";
import type { Places } from "./place.ts";
import type { HeadPages, Page } from "./types.ts";

type Which = NewStory["which"];
type AskedHead = Extract<Asked, { k: "head" }>;
const OTHER: Readonly<Record<Which, Which>> = { header: "footer", footer: "header" };
const keyOf = (which: Which, pages: HeadPages): string => `${which} ${pages}`;

/** Which headers and footers each section has of its own, as the file's markup names them, drawn or not. */
interface Heads {
  readonly own: readonly Set<string>[];
  /** The sections, from 1, whose first page has its own. */
  readonly first: Set<number>;
  even: boolean;
}

const KINDS: Readonly<Record<string, HeadPages>> = { default: "all", first: "first", even: "even" };

function headsOf({ doc }: Layout): Heads {
  const main = mainDocumentPart(doc);
  const [n, rels] = [namedPart(doc, main), relationshipsOf(doc, main)];
  if (n === null) return { own: [], first: new Set(), even: false };
  const own = sectionProps(n).map((sect) => {
    const named = [...partsAt(n, rels, sect).own].map((key) => key.split(" ") as [string, string]);
    return new Set(named.map(([which, kind]) => keyOf(which === "hdr" ? "header" : "footer", KINDS[kind] ?? "all")));
  });
  return { own, first: new Set(firstPageSections(n)), even: evenAndOddPages(namedPart(doc, related(rels, "settings"))) };
}

/** Whether section `k` (from 1) draws one for these pages. */
const drawn = (h: Heads, k: number, pages: HeadPages): boolean => (pages === "first" ? h.first.has(k) : pages === "even" ? h.even : true);
/** Whether section `k` or one before it has one, which it then shows. */
const has = (h: Heads, k: number, key: string): boolean => h.own.slice(0, k).some((o) => o.has(key));

class Sections {
  readonly #draft: Draft;
  readonly #layout: Layout;
  readonly #places: Places;
  readonly #heads: Heads;

  constructor(draft: Draft, layout: Layout, places: Places) {
    this.#draft = draft;
    this.#layout = layout;
    this.#places = places;
    this.#heads = headsOf(layout);
  }

  /** What names section `k` (from 1) to the engine: the break that ends it, else the last standing line of the body. */
  named(k: number, edit: number): Pick<SetSection, "anchor" | "after"> {
    const sections = sectionsOf(this.#layout);
    const own = sections[k - 1]?.line;
    const body = this.#layout.lines.filter((l) => l.scope === "body");
    if (own !== undefined && own !== null) return { anchor: own as AnchorId };
    if (k < sections.length)
      throw new Unwritten({ edit, code: "section_unshown", said: `Section ${k} ends in a paragraph that a pending change strikes: accept or reject that change in a call before this one.` });
    const from = body.findLastIndex((l) => l.kind === "section_mark");
    const last = body.findLast((l, i) => i > from && l.path.length === 1 && this.#places.standing(l));
    if (last !== undefined) return { anchor: last.line };
    const before = body[from];
    if (before !== undefined) return { anchor: before.line, after: true };
    const some = body.at(-1);
    if (some === undefined) throw new Unwritten({ edit, code: "body_empty", said: "The body has no line, so its section cannot be named: put a line of text in it first." });
    return { anchor: this.#places.after(some, Number.POSITIVE_INFINITY).anchor };
  }

  /** A header or footer written for the pages asked, and a copy of what they show for each other page it would change. */
  async head(a: AskedHead): Promise<void> {
    const { which, pages, edit } = a;
    const h = this.#heads;
    const count = h.own.length;
    const key = keyOf(which, pages);
    const at = a.section ?? 1;
    const refuse = (said: string): Unwritten => new Unwritten({ edit, code: "head_exists", said });
    if (drawn(h, at, pages) && (h.own[at - 1]?.has(key) === true || (a.section === undefined && has(h, at, key))))
      throw refuse(this.#existsSaid(a, at));
    const turnsOn = !drawn(h, at, pages);
    const makes = new Map<number, NewStory[]>();
    const make = (k: number, story: NewStory): void => {
      makes.set(k, [...(makes.get(k) ?? []), story]);
      h.own[k - 1]?.add(keyOf(story.which, pages));
    };
    const kind = pages === "all" ? ("every" as const) : pages;
    /** Section `k`'s pages of this kind show what is asked, or go on showing what they show now. */
    const words = (k: number): void => make(k, { which, pages: kind });
    const kept = (k: number, w: Which): void => make(k, { which: w, pages: kind, copy: true });
    if (pages === "even" && turnsOn) {
      // Odd and even pages part in the whole file at once, and a section shows the one before's of each: each section
      // whose even pages would then show anything but what they show now has theirs written.
      const whole = a.section === undefined;
      for (let k = 1; k <= count; k++)
        for (const w of [which, OTHER[which]]) {
          const own = ["all", "even"].some((p) => h.own[k - 1]?.has(`${w} ${p}`) === true);
          if (w === which && (whole ? k === 1 || own : k === at)) words(k);
          else if (own ? !(w === which && whole) : k === 1 ? has(h, 1, keyOf(w, "all")) : w === which && !whole && k === at + 1) kept(k, w);
        }
      h.even = true;
    } else {
      words(at);
      // With a first page of its own, the section draws one of the other kind there too, an old one or none.
      if (turnsOn && (has(h, at, keyOf(OTHER[which], "all")) || has(h, at, keyOf(OTHER[which], pages)))) kept(at, OTHER[which]);
      const whole = a.section === undefined && pages !== "first";
      if (!whole && at < count && drawn(h, at + 1, pages))
        for (const { which: w } of makes.get(at) ?? []) if (h.own[at]?.has(keyOf(w, pages)) !== true) kept(at + 1, w);
      if (pages === "first") h.first.add(at);
    }
    // The words go into the first one made of each section; the engine names those made in the order they are asked.
    const ops = [...makes].map(([k, all]) => {
      const make = all.toSorted((x, y) => Number(x.copy === true) - Number(y.copy === true));
      return { edit, op: { op: "set_section" as const, ...this.named(k, edit), make } };
    });
    const wrote = await this.#draft.write(ops);
    for (const op of ops) {
      const anchor = op.op.make[0]?.copy === true ? undefined : wrote.get(op)?.[1];
      if (anchor !== undefined) await this.#words(anchor, a);
    }
  }

  /** The words of a header or footer, whose one paragraph `anchor` is. */
  async #words(anchor: AnchorId, a: AskedHead): Promise<void> {
    const { edit } = a;
    const [first, ...rest] = a.typed.blocks as readonly [NewBlock, ...NewBlock[]];
    const { text = "", marks, fields, links } = first;
    this.#draft.by.push([anchor, edit]);
    if (text !== "")
      await this.#draft.write([
        { edit, op: { op: "replace_text", anchor, expect: "", replace: text, ...(marks === undefined ? {} : { marks }), ...(fields === undefined ? {} : { fields }) } },
      ]);
    const insert = { edit, op: { op: "insert_blocks" as const, where: "after" as const, anchor, blocks: rest } };
    const more = rest.length === 0 ? [] : ((await this.#draft.write([insert])).get(insert) ?? []);
    const on = (op: DocOp): DocOp =>
      "anchor" in op && op.anchor.startsWith("@") ? { ...op, anchor: [anchor, ...more][Number(op.anchor.slice(1))] ?? anchor } : op;
    const linked = (links ?? []).map((l): DocOp => ({ op: "set_link", anchor, ...l }));
    for (const op of [...linked, ...a.typed.formats.map(on)]) await this.#draft.write([{ edit, op }]);
  }

  #existsSaid({ which, pages }: AskedHead, at: number): string {
    const name = `${pages === "all" ? "" : `${pages}-page `}${which}`;
    const { lines } = this.#layout;
    const tag = new RegExp(`^\\[sections? (?:\\d+, )*${at}(?:, \\d+)* · [^\\]]*\\b${name}\\b`, "u");
    const line = lines.find((l) => l.part === which && tag.test(l.text))?.line;
    const how = line === undefined ? "change its lines" : `change its line ${line} with { line, text }`;
    return `Section ${at} has a ${name} already: ${how}${this.#heads.own.length > 1 ? ", or name another `section`" : ""}.`;
  }

  /** The operation that gives section `k` this page; its tables keep their widths unless `refit`. */
  async page(k: number, page: Page, edit: number, refit: boolean, named = this.named(k, edit)): Promise<void> {
    const tables = this.#layout.lines.filter((l) => l.scope === "body" && l.kind === "table" && this.#places.standing(l)).map((l) => l.line);
    const keep = refit || tables.length === 0 ? {} : { keepWidths: tables };
    await this.#draft.write([{ edit, op: { op: "set_section", ...named, ...setupOf(page), ...(page.start === undefined ? {} : { start: page.start }), ...keep } }]);
  }

  /** A section break before a line, and the page of what follows it. */
  async broken(line: Laid, page: Page, edit: number, refit: boolean): Promise<void> {
    const { start = "nextPage", ...rest } = page;
    await this.#draft.write([{ edit, op: { op: "insert_blocks", where: "before", anchor: line.line, blocks: [{ text: "", section: { start } }] } }]);
    if (Object.keys(rest).length > 0) await this.page(0, rest, edit, refit, { anchor: line.line });
  }
}

function setupOf({ paper, orientation, margins, columns, numbersFrom }: Page): PageSetup {
  const named = typeof paper === "string" ? PAPERS.find(([name]) => name === paper) : undefined;
  const sides = typeof paper === "object" ? ([paper.width, paper.height] as const) : named === undefined ? undefined : ([named[1] / 20, named[2] / 20] as const);
  // Two sides given lie as they are given, a paper's name as the page lies now.
  const lies = orientation ?? (typeof paper === "object" ? (paper.width > paper.height ? "landscape" : "portrait") : undefined);
  return {
    ...(sides === undefined ? {} : { paper: sides }),
    ...(lies === undefined ? {} : { orientation: lies }),
    ...(margins === undefined ? {} : { margins }),
    ...(columns === undefined ? {} : { columns }),
    ...(numbersFrom === undefined ? {} : { pageNumbersFrom: numbersFrom }),
  };
}

/** The words of a head read in the notation of a line, less the place `read` shows before them. */
export const headLines = (text: string, layout: Layout): TypedLines =>
  typedLines(text.replace(/\r\n?/gu, "\n").replace(/^\[sections? [^\]]*\] ?/gmu, ""), storedPages(layout.doc) ?? 1);

/** Pages first, by the sections of the file given, then heads and feet, then what parts a section in two. */
export async function writeSections(draft: Draft, layout: Layout, asked: readonly Asked[], places: Places, onlyAsked: boolean): Promise<void> {
  if (!asked.some((a) => a.k === "page" || a.k === "head" || a.k === "section")) return;
  const s = new Sections(draft, layout, places);
  for (const a of asked) if (a.k === "page") await s.page(a.section, a.page, a.edit, !onlyAsked);
  for (const a of asked) if (a.k === "head") await s.head(a);
  for (const a of asked) if (a.k === "section") await s.broken(a.before, a.page, a.edit, !onlyAsked);
}

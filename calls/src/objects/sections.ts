// Pages, their heads and feet, and new sections, as the engine's set_section and its section break write them.
import { storedPages } from "@agentic-office/service/core";
import { PAPERS, typedLines, type TypedLines } from "@agentic-office/service/folder";
import type { AnchorId, DocOp, NewBlock, NewStory, PageSetup, SetSection } from "@agentic-office/types";
import { sectionsOf } from "../file.ts";
import type { Laid, Layout } from "../layout.ts";
import type { Asked } from "./asked.ts";
import { Unwritten, type Draft } from "./draft.ts";
import { headsGiven, type AskedHead } from "./heads.ts";
import type { Places } from "./place.ts";
import type { Page } from "./types.ts";

class Sections {
  readonly #draft: Draft;
  readonly #layout: Layout;
  readonly #places: Places;

  constructor(draft: Draft, layout: Layout, places: Places) {
    this.#draft = draft;
    this.#layout = layout;
    this.#places = places;
  }

  /** What names section `k` (from 1) to the engine: the break that ends it, else the last standing line of the body. */
  named(k: number, edit: number): Pick<SetSection, "anchor" | "after"> {
    const sections = sectionsOf(this.#layout);
    const own = sections[k - 1]?.line;
    const body = this.#layout.lines.filter((l) => l.scope === "body");
    if (own !== undefined && own !== null) return { anchor: own as AnchorId };
    if (k < sections.length)
      throw new Unwritten({ edit, code: "section_unshown", said: `Section ${k} ends where no line shows it: in a paragraph that a pending change strikes, which a call before this one can accept or reject, or in a content control, where it is changed in Word.` });
    const from = body.findLastIndex((l) => l.kind === "section_mark");
    const last = body.findLast((l, i) => i > from && l.path.length === 1 && this.#places.standing(l));
    if (last !== undefined) return { anchor: last.line };
    const before = body[from];
    if (before !== undefined) return { anchor: before.line, after: true };
    const some = body.at(-1);
    if (some === undefined) throw new Unwritten({ edit, code: "body_empty", said: "The body has no line, so its section cannot be named: put a line of text in it first." });
    return { anchor: this.#places.after(some, Number.POSITIVE_INFINITY).anchor };
  }

  /** The headers and footers of all the edits that ask for some, each section's in one operation. */
  async heads(asked: readonly AskedHead[]): Promise<void> {
    const given = headsGiven(this.#layout, asked);
    const ops = given.flatMap((all, k) => {
      const edit = all[0]?.edit;
      if (edit === undefined) return [];
      const make = all.map((g): NewStory => ({ which: g.which, pages: g.pages === "all" ? "every" : g.pages, ...(g.words === null ? { copy: true } : {}) }));
      return [{ edit, all, op: { op: "set_section" as const, ...this.named(k + 1, edit), make } }];
    });
    const wrote = await this.#draft.write(ops);
    // Those with words are asked first, and the engine names what it made in the order asked, after the section itself.
    for (const o of ops)
      for (const [k, { words }] of o.all.entries()) {
        const anchor = words === null ? undefined : wrote.get(o)?.[k + 1];
        if (anchor !== undefined && words !== null) await this.#words(anchor, words);
      }
  }

  /** The words of a header or footer, whose one paragraph `anchor` is. */
  async #words(anchor: AnchorId, a: AskedHead): Promise<void> {
    const { edit } = a;
    const [first, ...rest] = a.typed.blocks as readonly [NewBlock, ...NewBlock[]];
    const { text = "", marks, fields, links } = first;
    this.#draft.by.set(anchor, edit);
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
  const heads = asked.filter((a) => a.k === "head");
  if (heads.length > 0) await s.heads(heads);
  for (const a of asked) if (a.k === "section") await s.broken(a.before, a.page, a.edit, !onlyAsked);
}

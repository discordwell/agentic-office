// The body of a cut, section by section: each of the sections its lines are in, or its headers and footers are of, with
// its paper, margins and columns. A section names the headers and footers alone that the cut has lines of, and its notes
// start at the number they have in the file.
import { markupAt } from "../constructs/xml.ts";
import { goneAt } from "../join/theme.ts";
import { SECT_ORDER } from "../join/sections.ts";
import { placed, type Item, type Source } from "../join/source.ts";
import { partKey, type Relationship } from "../opc/index.ts";
import { attr, child, children, sectionProps, wVal, type Named } from "../wml/index.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";
import type { CutStory } from "./story.ts";

const HEADS: ReadonlySet<string> = new Set(["w:headerReference", "w:footerReference"]);
const NOTES = [
  { mark: "w:footnoteReference", kind: "fn", pr: "footnotePr" },
  { mark: "w:endnoteReference", kind: "en", pr: "endnotePr" },
] as const;

export interface BodyOf {
  readonly n: Named;
  /** The body element, and the elements the cut takes of it, in order. */
  readonly body: number;
  readonly elements: readonly number[];
  readonly rels: readonly Relationship[];
  /** The headers and footers the cut has lines of, by partKey. */
  readonly heads: ReadonlySet<string>;
  readonly settings: Named | null;
  /** The number of each note, by "fn:<w:id>" and "en:<w:id>", in the order the body refers to them. */
  readonly numbers: ReadonlyMap<string, number>;
}

export class CutSections {
  private readonly b: BodyOf;
  private readonly source: Source;
  private readonly sects: readonly number[];
  /** The sections the cut has, in order. */
  private readonly some: readonly number[];
  /** The file's section properties that each of the cut's are, in order. */
  readonly written: number[] = [];
  /** Two notes of one section with others between them in the file: the second one's number cannot be said. */
  gap = false;

  constructor(b: BodyOf, source: Source) {
    this.b = b;
    this.source = source;
    this.sects = sectionProps(b.n);
    const has = new Set(b.elements.map((el) => this.of(el)));
    const heads = this.headsNamed(has);
    const named = new Set(heads.map((h) => h.ref));
    for (const { section } of heads) has.add(section);
    this.some = [...has].filter((k) => k >= 0).sort((x, y) => x - y);
    source.add(this.sects.flatMap((s) => children(b.n, s).filter((c) => (HEADS.has(b.n.name[c] ?? "") && !named.has(c)) || b.n.name[c] === "w:printerSettings").map((c) => goneAt(b.n, c))));
    source.add(this.noteStarts());
  }

  /** The section an element is in: the first whose properties come after it starts, else the last. */
  private of(el: number): number {
    const k = this.sects.findIndex((s) => s > el);
    return k < 0 ? this.sects.length - 1 : k;
  }

  /** A reference to each of the headers and footers taken: in a section the cut has already, else in the first that has one. */
  private headsNamed(has: ReadonlySet<number>): { readonly ref: number; readonly section: number }[] {
    const { n, rels, heads } = this.b;
    const out = new Map<string, { readonly ref: number; readonly section: number }>();
    for (const [section, s] of this.sects.entries())
      for (const ref of children(n, s)) {
        const part = HEADS.has(n.name[ref] ?? "") ? (rels.find((r) => r.id === attr(n, ref, "r", "id"))?.part ?? null) : null;
        if (part === null || !heads.has(partKey(part))) continue;
        const had = out.get(partKey(part));
        if (had === undefined || (has.has(section) && !has.has(had.section))) out.set(partKey(part), { ref, section });
      }
    return [...out.values()];
  }

  /** Where the notes of each section start, where they would not start there by themselves. */
  private noteStarts(): XmlSplice[] {
    const { n, elements, numbers, settings } = this.b;
    const items = new Map<number, Item[]>();
    const splices: XmlSplice[] = [];
    for (const { mark, kind, pr } of NOTES) {
      let next = 1;
      let last = -1;
      for (const el of elements)
        for (let i = el; i < (n.t.pair[el] ?? el); i++) {
          if (n.name[i] !== mark) continue;
          const number = numbers.get(`${kind}:${attr(n, i, "w", "id") ?? ""}`);
          const k = this.of(el);
          const sect = this.sects[k];
          if (number === undefined || sect === undefined) continue;
          if (k !== last && number !== next && counts(n, sect, settings, pr)) {
            const m = markupAt(n, sect);
            const own = child(n, sect, `w:${pr}`);
            const says = [...(own < 0 ? [] : children(n, own).filter((c) => !["w:numStart", "w:numRestart"].includes(n.name[c] ?? "")).map((c) => this.source.element(c)))];
            const xml = `<${m.w.el(pr)}>${says.join("")}${m.tag("numStart", [["w:val", `${number}`]], true)}${m.tag("numRestart", [["w:val", "eachSect"]], true)}</${m.w.el(pr)}>`;
            if (own < 0) items.set(sect, [...(items.get(sect) ?? []), { name: `w:${pr}`, xml }]);
            else splices.push({ ...elementRange(n.t, own), text: xml });
          }
          if (k === last && number !== next) this.gap = true;
          last = k;
          next = number + 1;
        }
    }
    return [...splices, ...[...items].flatMap(([sect, own]) => placed(n, sect, children(n, sect), own, SECT_ORDER))];
  }

  private text(k: number): string {
    const sect = this.sects[k];
    return sect === undefined ? "" : this.source.element(sect);
  }

  /** The body's blocks into the story, and the properties of its last section, which end the body. */
  write(story: CutStory): string {
    const { n, body } = this.b;
    const pPr = story.m.w.el("pPr");
    const ends = (k: number): void => {
      story.paragraph(`<${pPr}>${this.text(k)}</${pPr}>`);
      this.written.push(this.sects[k] ?? -1);
    };
    const last = this.some.at(-1) ?? -1;
    let k = 0;
    // The sections before the first block have no lines but in their headers.
    const upTo = (section: number): void => {
      for (; (this.some[k] ?? section) < section; k++) ends(this.some[k] ?? 0);
    };
    // The last block ends the last section itself, as a paragraph that holds a section break does.
    let closed = false;
    story.blocks(body, (block, next) => {
      const own = this.of(block);
      const inside = (this.sects[own] ?? -1) > block && (this.sects[own] ?? -1) < (n.t.pair[block] ?? block);
      closed = inside && own === last;
      if (inside) this.written.push(this.sects[own] ?? -1);
      if (next === undefined) {
        if (own === last) return;
      } else if (this.of(next) === own) return;
      if (inside) k += 1;
      upTo(next === undefined ? last : this.of(next));
    }, (first) => upTo(this.of(first)));
    upTo(last);
    if (closed) story.paragraph();
    if (this.some.length === 0) return "";
    const ending = closed ? Math.min(last + 1, this.sects.length - 1) : last;
    this.written.push(this.sects[ending] ?? -1);
    return this.text(ending);
  }
}

/** Whether the notes of a section count on through the document, so that a cut of it can say where they start. */
function counts(n: Named, sect: number, settings: Named | null, pr: "footnotePr" | "endnotePr"): boolean {
  const said = (x: Named | null, parent: number): string | undefined => {
    const el = x === null ? -1 : child(x, child(x, parent, `w:${pr}`), "w:numRestart");
    return x === null || el < 0 ? undefined : wVal(x, el);
  };
  return (said(n, sect) ?? said(settings, settings?.t.root ?? -1) ?? "continuous") === "continuous";
}

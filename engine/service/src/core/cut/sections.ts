// The body of a cut, section by section: each of the sections its lines are in, or its headers and footers are of, with
// its paper, margins and columns. A section names the headers and footers alone that the cut has lines of, or that a later
// section shows where one of those would else run on; and its notes start at the number they have in the file.
import { markupAt } from "../constructs/xml.ts";
import { goneAt } from "../join/theme.ts";
import { SECT_ORDER } from "../join/sections.ts";
import { first, placed, type Source } from "../join/source.ts";
import { partKey, type Relationship } from "../opc/index.ts";
import { attr, child, children, sectionProps, wVal, type Named } from "../wml/index.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";
import type { CutStory } from "./story.ts";

const HEADS: ReadonlySet<string> = new Set(["w:headerReference", "w:footerReference"]);
const NOTES = [
  { mark: "w:footnoteReference", pr: "w:footnotePr" },
  { mark: "w:endnoteReference", pr: "w:endnotePr" },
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
}

export class CutSections {
  private readonly b: BodyOf;
  private readonly source: Source;
  private readonly sects: readonly number[];
  /** The sections the cut has, in order. */
  private readonly some: readonly number[];
  /** The section of the file, from 0, that each of the cut's is, in order; null for one of the cut's own. */
  readonly written: (number | null)[] = [];
  /** The headers and footers the cut shows, by partKey: those asked for, and what a later section shows in their place. */
  readonly shown: Set<string> = new Set();
  /** Two notes of one section with others between them in the file: the second one's number cannot be said. */
  gap = false;

  constructor(b: BodyOf, source: Source) {
    this.b = b;
    this.source = source;
    this.sects = sectionProps(b.n);
    const has = new Set(b.elements.map((el) => this.of(el)));
    const refs = this.heads();
    // A header asked for stands in a section that the cut has, else in the first of the file that names it.
    for (const head of b.heads) {
      const at = refs.flatMap((own, k) => ([...own.values()].includes(head) ? [k] : []));
      if (at.length > 0 && !at.some((k) => has.has(k))) has.add(at.find((k) => [...this.ownOf(k).values()].includes(head)) ?? at[0] ?? 0);
    }
    this.some = [...has].filter((k) => k >= 0).sort((x, y) => x - y);
    for (const s of this.sects)
      source.add(children(b.n, s).filter((c) => HEADS.has(b.n.name[c] ?? "") || b.n.name[c] === "w:printerSettings").map((c) => goneAt(b.n, c)));
    source.add(this.references(refs));
    // A page of its own look, with no header or footer to show for it, is one that programs drop.
    if (this.shown.size === 0) source.add(this.sects.flatMap((s) => children(b.n, s).filter((c) => b.n.name[c] === "w:titlePg").map((c) => goneAt(b.n, c))));
    source.add(this.noteStarts());
  }

  /** The section an element is in: the first whose properties come after it starts, else the last. */
  private of(el: number): number {
    const k = this.sects.findIndex((s) => s > el);
    return k < 0 ? this.sects.length - 1 : k;
  }

  /** The part each header and footer reference of a section names, by "w:headerReference first" and so on. */
  private ownOf(k: number): Map<string, string> {
    const { n, rels } = this.b;
    return new Map(
      children(n, this.sects[k] ?? -1).flatMap((ref) => {
        const part = HEADS.has(n.name[ref] ?? "") ? (rels.find((r) => r.id === attr(n, ref, "r", "id"))?.part ?? null) : null;
        return part === null ? [] : [[`${n.name[ref]} ${attr(n, ref, "w", "type") ?? "default"}`, partKey(part)] as const];
      }),
    );
  }

  /** The headers and footers each section has, its own and those of the sections before it. */
  private heads(): ReadonlyMap<string, string>[] {
    let before: ReadonlyMap<string, string> = new Map();
    return this.sects.map((_, k) => (before = new Map([...before, ...this.ownOf(k)])));
  }

  /** The references of the cut's sections: to a header asked for, and to what a later section has in its place. */
  private references(refs: readonly ReadonlyMap<string, string>[]): XmlSplice[] {
    const { n, rels, heads } = this.b;
    const items = new Map<number, string[]>();
    for (const slot of new Set(refs.flatMap((x) => [...x.keys()]))) {
      let before: string | undefined;
      for (const k of this.some) {
        const part = refs[k]?.get(slot);
        const sect = this.sects[k];
        if (part === undefined || sect === undefined || part === before || (before === undefined && !heads.has(part))) continue;
        before = part;
        this.shown.add(part);
        const [name = "", type = ""] = slot.split(" ");
        const id = rels.find((r) => r.part !== null && partKey(r.part) === part)?.id ?? "";
        items.set(sect, [...(items.get(sect) ?? []), markupAt(n, sect).tag(name.slice("w:".length), [["w:type", type], ["r:id", id]], true)]);
      }
    }
    return [...items].map(([sect, xml]) => first(n, sect, xml.join("")));
  }

  /** What a section, or else the settings, say of its notes. */
  private says(k: number, pr: string, what: string): string | undefined {
    const { n, settings } = this.b;
    const own = child(n, child(n, this.sects[k] ?? -1, pr), what);
    if (own >= 0) return wVal(n, own);
    const all = settings === null ? -1 : child(settings, child(settings, settings.t.root, pr), what);
    return settings === null || all < 0 ? undefined : wVal(settings, all);
  }

  /** The number a reader sees at each note's mark, by its token; none for one with a mark of its own, or counted by the page. */
  private numbers(mark: string, pr: string, marks: readonly number[]): Map<number, number> {
    const { n } = this.b;
    const out = new Map<number, number>();
    let [next, last] = [1, -1];
    for (const i of marks) {
      const k = this.of(i);
      const start = Number(this.says(k, pr, "w:numStart") ?? 1) || 1;
      const restart = this.says(k, pr, "w:numRestart") ?? "continuous";
      if (out.size === 0 && last < 0) next = start;
      else if (k !== last && restart === "eachSect") next = start;
      last = k;
      if (n.name[i] !== mark || restart === "eachPage" || ["1", "true", "on"].includes(attr(n, i, "w", "customMarkFollows") ?? "")) continue;
      out.set(i, next++);
    }
    return out;
  }

  /** Where the notes of each section start, where they would not start there by themselves. */
  private noteStarts(): XmlSplice[] {
    const { n, elements } = this.b;
    const out: XmlSplice[] = [];
    for (const { mark, pr } of NOTES) {
      const marks = n.name.flatMap((name, i) => (name === mark ? [i] : []));
      const taken = elements.flatMap((el) => marks.filter((i) => el < i && i < (n.t.pair[el] ?? el)));
      if (taken.length === 0) continue;
      const [there, here] = [this.numbers(mark, pr, marks), this.numbers(mark, pr, taken)];
      let last = -1;
      let by = 0;
      for (const i of taken) {
        const [number, own] = [there.get(i), here.get(i)];
        const k = this.of(i);
        const sect = this.sects[k];
        if (number === undefined || own === undefined || sect === undefined) continue;
        if (k !== last) {
          by = number - own;
          last = k;
          if (by !== 0) out.push(...this.startAt(sect, pr, number));
          // The sections after one that starts anew count on from it, as they do in the file.
          for (const [x, count] of here) if (x > i && this.says(this.of(x), pr, "w:numRestart") !== "eachSect") here.set(x, count + by);
        } else if (number !== own) this.gap = true;
      }
    }
    return out;
  }

  private startAt(sect: number, pr: string, number: number): XmlSplice[] {
    const { n } = this.b;
    const m = markupAt(n, sect);
    const own = child(n, sect, pr);
    const says = own < 0 ? [] : children(n, own).filter((c) => !["w:numStart", "w:numRestart"].includes(n.name[c] ?? "")).map((c) => this.source.element(c));
    const el = m.w.el(pr.slice("w:".length));
    const xml = `<${el}>${says.join("")}${m.tag("numStart", [["w:val", `${number}`]], true)}${m.tag("numRestart", [["w:val", "eachSect"]], true)}</${el}>`;
    return own < 0 ? placed(n, sect, children(n, sect), [{ name: pr, xml }], SECT_ORDER) : [{ ...elementRange(n.t, own), text: xml }];
  }

  private text(k: number, also: readonly XmlSplice[] = []): string {
    const sect = this.sects[k];
    return sect === undefined ? "" : this.source.element(sect, also);
  }

  /** The body's blocks into the story, and the properties of its last section, which end the body. */
  write(story: CutStory): string {
    const { n, body } = this.b;
    const pPr = story.m.w.el("pPr");
    const ends = (k: number): void => {
      story.paragraph(`<${pPr}>${this.text(k)}</${pPr}>`);
      this.written.push(k);
    };
    const last = this.some.at(-1) ?? -1;
    let k = 0;
    const upTo = (section: number): void => {
      for (; (this.some[k] ?? section) < section; k++) ends(this.some[k] ?? 0);
    };
    // The last block ends the last section itself, as a paragraph that holds a section break does.
    let closed = false;
    story.blocks(
      body,
      (block, next) => {
        const own = this.of(block);
        const inside = (this.sects[own] ?? -1) > block && (this.sects[own] ?? -1) < (n.t.pair[block] ?? block);
        closed = inside && own === last;
        if (inside) this.written.push(own);
        if (next === undefined ? own === last : this.of(next) === own) return;
        if (inside) k += 1;
        upTo(next === undefined ? last : this.of(next));
      },
      (block) => upTo(this.of(block)),
    );
    upTo(last);
    if (this.some.length === 0) return "";
    if (!closed) {
      this.written.push(last);
      return this.text(last);
    }
    // What the file has after it is not in the cut: a section on the same page, with no line of its own.
    story.paragraph();
    const sect = this.sects[last] ?? -1;
    const type = child(n, sect, "w:type");
    const xml = markupAt(n, sect).tag("type", [["w:val", "continuous"]], true);
    this.written.push(null);
    return this.text(last, type < 0 ? placed(n, sect, children(n, sect), [{ name: "w:type", xml }], SECT_ORDER) : [{ ...elementRange(n.t, type), text: xml }]);
  }
}

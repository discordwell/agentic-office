// Shared strings: new text reuses the index of an equal plain string, or is appended before </sst> with count and
// uniqueCount moved when the file has them. A workbook with no shared-string part gets inline strings, its own
// convention. At the turn's end, an entry no cell reads any more is blanked in place, so every index stays where it
// was and text a person asked to remove leaves the file.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { partXml, type PartEdit } from "../opc/index.ts";
import { later } from "../later.ts";
import { HOLDS, HOLDS_BITS, once, type CellRows, type WorkbookModel } from "../sml/index.ts";
import {
  attributesOf,
  childElements,
  elementRange,
  localName,
  spliceXml,
  tagName,
  textContent,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import { spaceAttr, xstring } from "../calc/cells.ts";
import type { TextSlot } from "./cell-xml.ts";

const prefixOf = (t: XmlTokens, i: number): string => {
  const name = tagName(t, i);
  return name.slice(0, name.length - localName(name).length);
};

/** The <si> elements, in index order. */
function items(t: XmlTokens): number[] {
  return childElements(t, t.root).filter((k) => localName(tagName(t, k)) === "si");
}

/** An <si> that holds one <t> and nothing else: no runs, no phonetic text. */
function plainText(t: XmlTokens, si: number): string | null {
  const kids = childElements(t, si);
  const only = kids[0];
  if (kids.length !== 1 || only === undefined || localName(tagName(t, only)) !== "t") return null;
  return textContent(t, only);
}

/** How many entries there are, and the first of each plain text. */
const plainTexts = (t: XmlTokens): { readonly count: number; readonly first: ReadonlyMap<string, number> } =>
  once(t, "plain texts", [], () => {
    const first = new Map<string, number>();
    const list = items(t);
    for (const [i, si] of list.entries()) {
      const text = plainText(t, si);
      if (text !== null && !first.has(text)) first.set(text, i);
    }
    return { count: list.length, first };
  });

/** The writer's view of the shared-string table for one batch. */
export class StringTable {
  private readonly part: PartName | null;
  private readonly tokens: XmlTokens | null;
  /** Each plain text by its first index. A batch that writes no text has no use for them. */
  private readonly plain: () => Map<string, number>;
  private readonly added: string[] = [];
  private refs = 0;

  constructor(doc: OpenDocument, model: WorkbookModel) {
    this.part = model.strings.part;
    const read = this.part === null ? undefined : partXml(doc, this.part);
    this.tokens = read?.ok === true ? read.xml.tokens : null;
    const t = this.tokens;
    this.plain = later(() => new Map(t === null ? [] : plainTexts(t).first));
  }

  /** Where a new text value goes. Each call is one more cell that reads the table. */
  slot(s: string): TextSlot {
    if (this.tokens === null) return { kind: "inline" };
    this.refs++;
    const had = this.plain().get(s);
    if (had !== undefined) return { kind: "shared", index: had };
    const index = plainTexts(this.tokens).count + this.added.length;
    this.added.push(s);
    this.plain().set(s, index);
    return { kind: "shared", index };
  }

  /** A cell that read the table holds something else now. */
  release(): void {
    if (this.tokens !== null) this.refs--;
  }

  /** `n` cells more read the table: a copied sheet's. */
  held(n: number): void {
    if (this.tokens !== null) this.refs += n;
  }

  /** The part with its new entries and counts, or null when the batch changed neither. */
  edit(): PartEdit | null {
    const t = this.tokens;
    if (t === null || this.part === null || (this.added.length === 0 && this.refs === 0))
      return null;
    const p = prefixOf(t, t.root);
    const splices: XmlSplice[] = [];
    const count = (name: string, delta: number): void => {
      const a = attributesOf(t, t.root).find((x) => x.name === name);
      const n = a === undefined ? Number.NaN : Number(a.raw);
      if (a !== undefined && Number.isInteger(n) && delta !== 0)
        splices.push({ from: a.valueStart, to: a.valueEnd, text: String(Math.max(0, n + delta)) });
    };
    count("count", this.refs);
    count("uniqueCount", this.added.length);
    const entries = this.added
      .map((s) => `<${p}si><${p}t${spaceAttr(s)}>${xstring(s)}</${p}t></${p}si>`)
      .join("");
    if (entries !== "") {
      if (t.kind[t.root] === TOKEN.empty) {
        const r = elementRange(t, t.root);
        const head = t.source.slice(r.from, r.to).replace(/\s*\/>$/u, "");
        return {
          part: this.part,
          text: spliceXml(t.source, [
            {
              from: r.from,
              to: r.to,
              text: `${spliceText(head, splices, r.from)}>${entries}</${tagName(t, t.root)}>`,
            },
          ]),
        };
      }
      const end = t.start[t.pair[t.root] ?? t.root] ?? t.source.length;
      splices.push({ from: end, to: end, text: entries });
    }
    return { part: this.part, text: spliceXml(t.source, splices) };
  }
}

/** Splices that fall inside a text starting at `base` in the source, applied to it. */
function spliceText(text: string, splices: readonly XmlSplice[], base: number): string {
  return spliceXml(
    text,
    splices.map((s) => ({ from: s.from - base, to: s.to - base, text: s.text })),
  );
}

/** The shared strings that cells of a piece name. */
const namedIn = (p: CellRows): ReadonlySet<number> =>
  once(p, "strings named", [], () => {
    const out = new Set<number>();
    const c = p.columns;
    for (let n = 0; n < p.count; n++) if (((c?.kinds[n] ?? 0) & HOLDS_BITS) === HOLDS.shared) out.add(c?.values[n] ?? -1);
    return out;
  });
const piecesOf = (model: WorkbookModel): CellRows[] => model.sheets.flatMap((s) => (s.part === null ? [] : s.cells.parts));

export interface StringsState {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}

/**
 * At the turn's end: each entry that a cell read at the base, or that the turn appended, and that no cell reads in
 * the draft, blanked in place to an empty <si>. Null when none is left to blank.
 */
export function blankOrphanStrings(base: StringsState, draft: StringsState): PartEdit | null {
  const part = draft.model.strings.part;
  const read = part === null ? undefined : partXml(draft.doc, part);
  if (part === null || read === undefined || !read.ok) return null;
  const now = piecesOf(draft.model);
  const [still, unique] = [new Set(now), draft.model.strings.unique];
  // An entry that a piece of rows which stands as it stood names is named.
  const left = new Set(piecesOf(base.model).flatMap((p) => (still.has(p) ? [] : [...namedIn(p)])));
  for (let i = base.model.strings.part === null ? 0 : base.model.strings.unique; i < unique; i++) left.add(i);
  for (const p of now) {
    if (left.size === 0) return null;
    const named = namedIn(p);
    for (const i of left) if (named.has(i)) left.delete(i);
  }
  const t = read.xml.tokens;
  const p = prefixOf(t, t.root);
  const splices: XmlSplice[] = [];
  const all = items(t);
  for (const i of [...left].sort((a, b) => a - b)) {
    const si = all[i];
    if (si === undefined || plainText(t, si) === "") continue;
    const r = elementRange(t, si);
    splices.push({ from: r.from, to: r.to, text: `<${p}si><${p}t/></${p}si>` });
  }
  return splices.length === 0 ? null : { part, text: spliceXml(t.source, splices) };
}

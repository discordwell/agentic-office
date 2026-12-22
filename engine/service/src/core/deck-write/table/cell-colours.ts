// A table cell's colours, its own fill and its words' own, taken from one cell and put on another, each as its XML
// (ECMA-376 Part 1, 21.1.3.17 a:tcPr, 21.1.2.3.9 a:rPr): on the look a new cell copies, or on a cell that stands
// (color_cell), whose words, borders, margins and other marks stay as they are. A cell with neither is plain: the
// table's style fills it and colours its words, so words set pale for a cell's own fill never land on the style's.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, ColorRef } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { A, R } from "../../pml/xml.ts";
import { localName, namespaceOf, tagName } from "../../xml/access.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import { TOKEN, type XmlTokens } from "../../xml/tokenize.ts";
import { colorXml } from "../class-look.ts";
import { FILLS, newEl, readEl, RPR_KIDS, TCPR_KIDS, withKid, writeEl, type El, type ElKid } from "../el.ts";
import { unitAt } from "../units.ts";
import type { DeckWork } from "../work.ts";
import { cellLookAt, type CellLook } from "./look.ts";
import { cellEdited, onText } from "./text-size.ts";

/** A cell's own fill and its words' own colour; null for none. */
export interface CellColours {
  readonly fill: ElKid | null;
  readonly ink: ElKid | null;
}
export const PLAIN: CellColours = { fill: null, ink: null };

/** A colour as an op names it, six hex digits or a theme colour, as a solid fill in the DrawingML prefix `a`. */
export const solidXml = (a: string, color: string): string =>
  colorXml(a, /^[0-9A-Fa-f]{6}$/u.test(color) ? { rgb: color.toUpperCase(), mods: [] } : { slot: color as ColorRef, mods: [] });

/** A cell's fill or its words' colour as an op names it; "none" for a fill that draws nothing. */
export const painted = (a: string, color: string): ElKid =>
  color === "none" ? { ns: A, local: "noFill", xml: `<${a}noFill/>` } : { ns: A, local: "solidFill", xml: solidXml(a, color) };

const fillOf = (el: El | null): ElKid | null => el?.kids.find((k) => k.ns === A && FILLS.includes(k.local)) ?? null;

/** The colours of a look: its fill, and its first run's colour, or its end mark's where it has no run. */
export function coloursOf(look: CellLook): CellColours {
  const run = look.para?.items.find((x) => x.kind === "run");
  return { fill: fillOf(look.props), ink: fillOf(run?.kind === "run" ? run.rPr : (look.para?.end ?? null)) };
}

const inked = (el: El, ink: ElKid | null): El => withKid(el, FILLS, A, ink, RPR_KIDS);

/** The look in these colours, in the DrawingML prefix `a` (with its colon). */
export function lookIn(look: CellLook, c: CellColours, a: string): CellLook {
  const p = look.para;
  const own = look.props ?? (c.fill === null ? null : newEl(`${a}tcPr`));
  const props = own === null ? null : withKid(own, FILLS, A, c.fill, TCPR_KIDS);
  const words = (el: El | null, name: string): El | null =>
    el === null && c.ink === null ? null : inked(el ?? newEl(`${a}${name}`), c.ink);
  const para =
    p === null
      ? null
      : {
          ...p,
          items: p.items.map((x) => (x.kind === "run" ? { ...x, rPr: words(x.rPr, "rPr"), raw: null } : x)),
          end: words(p.end, "endParaRPr"),
        };
  return { ...look, tcPr: props === null ? null : writeEl(props), props, para };
}

/** The splice that puts a cell's a:tcPr as `set` gives it, one made after its text where it has none and `set` fills it. */
export function onProps(t: XmlTokens, a: string, set: (el: El) => El): XmlSplice[] {
  const tag = (i: number, local: string): boolean =>
    (t.kind[i] === TOKEN.start || t.kind[i] === TOKEN.empty) &&
    localName(tagName(t, i)) === local &&
    namespaceOf(t, i) === A;
  const all = [...Array(t.count).keys()];
  const tc = all.find((i) => tag(i, "tc")) ?? -1;
  const own = all.find((i) => t.parent[i] === tc && tag(i, "tcPr"));
  const after = (i: number): number => t.start[(t.pair[i] ?? i) + 1] ?? 0;
  if (own !== undefined) {
    return [{ from: t.start[own] ?? 0, to: after(own), text: writeEl(set(readEl(t, own))) }];
  }
  const body = all.find((i) => t.parent[i] === tc && tag(i, "txBody"));
  const made = set(newEl(`${a}tcPr`));
  if (made.attrs.length + made.kids.length === 0 || body === undefined) return [];
  return [{ from: after(body), to: after(body), text: writeEl(made) }];
}

/** An a:tc's XML in these colours (text-size.ts cellEdited). */
export const cellIn = (xml: string, a: string, declarations: string, c: CellColours): string =>
  cellEdited(xml, declarations, (t) => [...onText(t, a, (el) => inked(el, c.ink)), ...onProps(t, a, (el) => withKid(el, FILLS, A, c.fill, TCPR_KIDS))]);

const notCell = (path: string, like: AnchorId, why: string): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path,
      problem: `{${like}} ${why}`,
      expected: "a cell of a table of this deck, or null for the plain look",
      didYouMean: null,
    },
  ],
});

/**
 * The look of a cell of any table of the deck, as the batch read it, for a cell written in the DrawingML prefix `a`
 * (with its colon); a look that names a part by relationship stays with its own slide.
 */
export function lookElsewhere(w: DeckWork, like: AnchorId, a: string, path: string): CellLook | RefusalReason {
  const found = unitAt(w.bound, like);
  if (!found.ok || found.value.kind !== "cell") return notCell(path, like, "is no table cell");
  const u = found.value;
  const [r, c] = u.body.cell ?? [0, 0];
  const cell = u.piece.table?.rows[r]?.cells[c];
  const t = w.plan.tokens(u.slide.part);
  if (cell === undefined) return notCell(path, like, "is no table cell");
  const look = cellLookAt(t, cell);
  const rel = prefixFor(t, R);
  const linked =
    rel !== null && [look.tcPr, look.bodyPr, look.lstStyle].some((x) => x?.includes(` ${rel}:`) === true);
  if (`${prefixFor(t, A) ?? ""}:` !== a || linked)
    return notCell(path, like, "has a look written for its own slide alone, such as a picture fill");
  return look;
}

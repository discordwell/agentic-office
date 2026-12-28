// doc.format's writes as formatting revisions (ECMA-376 17.13.5): a paragraph's style, list membership and clearing
// as one w:pPrChange, numbering alone included; and run formatting, each run of the span split at the span's ends with
// its text and properties as they were, the part inside given new properties with a w:rPrChange that records the
// earlier ones (props.ts).
import type { TurnStamp } from "@agentic-office/types";
import type { ScriptFonts } from "@agentic-office/contracts/marks";
import type { Named } from "../../wml/index.ts";
import {
  LANGUAGE_SLOTS,
  languageSlot,
  latinCopies,
  textSlot,
  type LanguageSlot,
} from "../../styles/slots.ts";
import { child, children } from "../../wml/index.ts";
import { elementRange, escapeAttribute, textContent } from "../../xml/index.ts";
import type { FontSlot } from "../../styles/props.ts";
import { withFonts, withSlots } from "./fonts.ts";
import type { RevisionIds } from "./ids.ts";
import { turnedItems, turnedProps, type Way } from "./leftward.ts";
import { withParagraph, type Inherited, type ParaSet } from "./para.ts";
import { PROPERTIES, savedProperties, type PropertyWrite } from "./props.ts";
import { wAt } from "./xml.ts";

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** What a batch's format ops set on one paragraph. `num` undefined: numbering as it is; null: out of its list. */
export interface ParagraphFormat {
  /** The paragraph style's id. */
  readonly style?: string;
  readonly clear?: boolean;
  readonly num?: { readonly numId: number; readonly ilvl: number } | null;
  /** The style the paragraph will have numbers it, so leaving the list writes numId 0. */
  readonly styleNumbers?: boolean;
  /** Its spacing, keep with next, alignment, border and fill. */
  readonly props?: ParaSet;
  /** What its style gives, which turning a property off overrides. */
  readonly inherited?: Inherited;
  /** No space between it and paragraphs of its style beside it (w:contextualSpacing): a list item our tools make. */
  readonly contextual?: true;
  /** The way it runs (w:bidi), from the page's edge where such words start where they stood at one side. */
  readonly way?: Way;
}

/** CT_PPrBase's elements after w:contextualSpacing. */
const AFTER_CONTEXTUAL = new Set([
  "w:mirrorIndents",
  "w:suppressOverlap",
  "w:jc",
  "w:textDirection",
  "w:textAlignment",
  "w:textboxTightWrap",
  "w:outlineLvl",
  "w:divId",
  "w:cnfStyle",
]);

/** CT_PPrBase's elements before w:numPr, after w:pStyle. */
const BEFORE_NUMPR = new Set([
  "w:keepNext",
  "w:keepLines",
  "w:pageBreakBefore",
  "w:framePr",
  "w:widowControl",
]);
/**
 * What clear keeps of a paragraph's properties (and the mark's w:rPr and w:sectPr, which PROPERTIES keeps), and of a
 * run's: the way its words run is theirs, not a look.
 */
const KEPT_BY_CLEAR = new Set(["w:pStyle", "w:numPr", "w:bidi"]);
export const KEPT_OF_RUN: ReadonlySet<string> = new Set(["w:rStyle", "w:rtl"]);

/** `items` with a w:contextualSpacing at its schema place when `on` and they have none. */
function withContextual(
  w: ReturnType<typeof wAt>,
  items: readonly { readonly name: string; readonly xml: string }[],
  on: boolean,
): { readonly name: string; readonly xml: string }[] {
  if (!on || items.some((x) => x.name === "w:contextualSpacing")) return [...items];
  const at = items.findIndex((x) => AFTER_CONTEXTUAL.has(x.name));
  const item = { name: "w:contextualSpacing", xml: `<${w.el("contextualSpacing")}/>` };
  return at < 0 ? [...items, item] : [...items.slice(0, at), item, ...items.slice(at)];
}

/**
 * Paragraph `p`'s properties as `f` sets them, as one w:pPrChange that records the earlier ones, or untracked on the
 * author's own new paragraph (props.ts). Numbering alone too: Word's Accept All leaves a w:numPr's w:ins pending.
 * `direct`: a direct save's, under a pending change of the author's own as it is (savedProperties).
 */
export const paragraphFormat = (
  n: Named,
  p: number,
  f: ParagraphFormat,
  ids: RevisionIds,
  stamp: TurnStamp,
  direct: boolean,
): PropertyWrite =>
  savedProperties(direct, n, p, "w:pPr", nextParagraphProps(n, p, f), ids, stamp);

/** Paragraph `p`'s property children with `f` applied, in schema order; its mark's and its section's left out. */
export function nextParagraphProps(n: Named, p: number, f: ParagraphFormat): string {
  const w = wAt(n.t, p);
  const pPr = child(n, p, "w:pPr");
  const kept = PROPERTIES["w:pPr"].kept as readonly string[];
  const props =
    pPr < 0
      ? []
      : children(n, pPr).filter(
          (c) => !kept.includes(n.name[c] ?? "") && n.name[c] !== "w:pPrChange",
        );
  let items = props.map((c) => ({ name: n.name[c] ?? "", xml: source(n, c) }));
  if (f.clear === true) items = items.filter((x) => KEPT_BY_CLEAR.has(x.name));
  if (f.style !== undefined) {
    const xml = `<${w.el("pStyle")} ${w.el("val")}="${escapeAttribute(f.style)}"/>`;
    items = [{ name: "w:pStyle", xml }, ...items.filter((x) => x.name !== "w:pStyle")];
  }
  if (f.num !== undefined) {
    const num = f.num ?? (f.styleNumbers === true ? { numId: 0, ilvl: 0 } : null);
    // A paragraph that joins a list takes the list level's indent, as Word's list buttons give it, so the items of
    // one list line up: its own indent goes.
    const joins = f.num !== null && f.num.numId !== 0;
    const without = items.filter((x) => x.name !== "w:numPr" && !(joins && x.name === "w:ind"));
    const at = without.findLastIndex((x) => x.name === "w:pStyle" || BEFORE_NUMPR.has(x.name)) + 1;
    items =
      num === null
        ? without
        : [
            ...without.slice(0, at),
            {
              name: "w:numPr",
              xml: `<${w.el("numPr")}><${w.el("ilvl")} ${w.el("val")}="${num.ilvl}"/><${w.el("numId")} ${w.el("val")}="${num.numId}"/></${w.el("numPr")}>`,
            },
            ...without.slice(at),
          ];
  }
  items = withContextual(w, items, f.contextual === true);
  if (f.props !== undefined) {
    const spacing = props.find((c) => n.name[c] === "w:spacing") ?? -1;
    items = withParagraph(w, n, items, spacing, f.props, f.inherited);
  }
  if (f.way !== undefined) items = turnedProps(w, items, f.way);
  return items.map((x) => x.xml).join("");
}

/** CT_RPr's elements in schema order, for placing a property a format adds. */
export const RPR_ORDER: readonly string[] = [
  "w:rStyle",
  "w:rFonts",
  "w:b",
  "w:bCs",
  "w:i",
  "w:iCs",
  "w:caps",
  "w:smallCaps",
  "w:strike",
  "w:dstrike",
  "w:outline",
  "w:shadow",
  "w:emboss",
  "w:imprint",
  "w:noProof",
  "w:snapToGrid",
  "w:vanish",
  "w:webHidden",
  "w:color",
  "w:spacing",
  "w:w",
  "w:kern",
  "w:position",
  "w:sz",
  "w:szCs",
  "w:highlight",
  "w:u",
  "w:effect",
  "w:bdr",
  "w:shd",
  "w:fitText",
  "w:vertAlign",
  "w:rtl",
  "w:cs",
  "w:em",
  "w:lang",
  "w:eastAsianLayout",
  "w:specVanish",
  "w:oMath",
];

/** The run properties a run format sets. Each mark: true or false; characterStyle: an id, or null to remove it. */
export interface RunFormat {
  readonly bold?: boolean;
  readonly italic?: boolean;
  /** null takes the run's own underline off, so its styles' shows. */
  readonly underline?: boolean | null;
  readonly strike?: boolean;
  readonly script?: "superscript" | "subscript" | "baseline";
  readonly characterStyle?: string | null;
  readonly clear?: boolean;
  /** The run's own face; null takes the run's own value off. */
  readonly color?: string | null;
  readonly highlight?: string | null;
  /** A typeface for every letter it formats, and for one script's alone (styles/run-fonts.ts). */
  readonly font?: string | null;
  readonly fonts?: ScriptFonts;
  /** Each slot of w:rFonts by its name, whatever the words: a typeface, or null to take the run's own off. */
  readonly slots?: ReadonlyMap<FontSlot, string | null>;
  /** Points. */
  readonly size?: number | null;
  /**
   * A language tag, set in the w:lang slot of its kind; null takes off the slot that checks the run's text. Its other
   * slots stay as they are, but for a copy of the Latin language it replaces or takes off.
   */
  readonly language?: string | null;
  /** Its words run from right to left (w:rtl), or not, bold, italic and sized as Word draws such words. */
  readonly leftward?: boolean;
}

/** The face elements a run format sets, or null to take one off. */
function faceElements(w: ReturnType<typeof wAt>, f: RunFormat): [string, string | null][] {
  const val = (local: string, v: string): string =>
    `<${w.el(local)} ${w.el("val")}="${escapeAttribute(v)}"/>`;
  const half = (pt: number): string => String(Math.round(pt * 2));
  const out: [string, string | null][] = [];
  if (f.color !== undefined) out.push(["w:color", f.color === null ? null : val("color", f.color)]);
  if (f.highlight !== undefined)
    out.push(["w:highlight", f.highlight === null ? null : val("highlight", f.highlight)]);
  if (f.size !== undefined)
    for (const local of ["sz", "szCs"])
      out.push([`w:${local}`, f.size === null ? null : val(local, half(f.size))]);
  return out;
}

function markElements(w: ReturnType<typeof wAt>, f: RunFormat): Map<string, string | null> {
  const toggle = (local: string, on: boolean | undefined): [string, string | null][] =>
    on === undefined
      ? []
      : [[`w:${local}`, on ? `<${w.el(local)}/>` : `<${w.el(local)} ${w.el("val")}="0"/>`]];
  const val = (local: string, v: string): string =>
    `<${w.el(local)} ${w.el("val")}="${escapeAttribute(v)}"/>`;
  return new Map<string, string | null>([
    ...faceElements(w, f),
    ...toggle("b", f.bold),
    ...toggle("i", f.italic),
    ...toggle("strike", f.strike),
    ...(f.underline === undefined
      ? []
      : [["w:u", f.underline === null ? null : val("u", f.underline ? "single" : "none")] as const]),
    ...(f.script === undefined
      ? []
      : [["w:vertAlign", val("vertAlign", f.script)] as [string, string]]),
    ...(f.characterStyle === undefined
      ? []
      : [
          ["w:rStyle", f.characterStyle === null ? null : val("rStyle", f.characterStyle)] as [
            string,
            string | null,
          ],
        ]),
  ]);
}

/**
 * The run properties a look copied for new text leaves out: those a folder line writes as its marks (b, i, u, s, sup,
 * sub), so the text reads back with the marks it was written with, and hiding, which a paragraph mark may carry alone.
 */
export const NOT_COPIED_LOOK: ReadonlySet<string> = new Set([
  "w:b",
  "w:bCs",
  "w:i",
  "w:iCs",
  "w:u",
  "w:strike",
  "w:dstrike",
  "w:vertAlign",
  "w:vanish",
  "w:specVanish",
  "w:webHidden",
]);

/** The words of a run, for the slots that draw and check them; null where the element is no run, as a mark's w:pPr. */
export const runText = (n: Named, run: number): string | null =>
  n.name[run] !== "w:r"
    ? null
    : children(n, run)
        .filter((c) => n.name[c] === "w:t")
        .map((c) => textContent(n.t, c))
        .join("");

/**
 * The run's property children with `f` applied, in schema order; the run's rPrChange and mark revisions left out.
 * `text`: the words they are for, where those are not the run's own.
 */
export function nextRunProps(n: Named, run: number, f: RunFormat, text?: string): string {
  const rPr = child(n, run, "w:rPr");
  const kept = PROPERTIES["w:rPr"].kept as readonly string[];
  const items = (rPr < 0 ? [] : children(n, rPr))
    .filter((c) => !kept.includes(n.name[c] ?? "") && n.name[c] !== "w:rPrChange")
    .map((c) => ({ name: n.name[c] ?? "", xml: source(n, c) }));
  return withFormat(
    wAt(n.t, run),
    f.clear === true ? items.filter((x) => KEPT_OF_RUN.has(x.name)) : items,
    f,
    text === undefined ? runText(n, run) : text,
  );
}

/**
 * `items` with w:lang's slot for `tag` set to it (styles/slots.ts), or with null the `slot` that checks the run's text
 * taken off, copies of a Latin language in other slots with it; its other slots kept (ECMA-376 17.3.2.20). Without a
 * slot left, no w:lang: the run then follows its styles' language.
 */
function withLanguage(
  w: ReturnType<typeof wAt>,
  items: readonly { readonly name: string; readonly xml: string }[],
  tag: string | null,
  slot: LanguageSlot,
): { readonly name: string; readonly xml: string }[] {
  const had = items.find((x) => x.name === "w:lang")?.xml ?? "";
  const local = (name: string): string => name.slice(name.indexOf(":") + 1);
  const target = tag === null ? slot : languageSlot(tag);
  const own = [...had.matchAll(/\s([^\s=/>]+)=(?:"([^"]*)"|'([^']*)')/gu)].map((m) => ({
    local: local(m[1] ?? ""),
    text: m[0],
    tag: m[2] ?? m[3] ?? "",
  }));
  const tagOf = (s: LanguageSlot): string | undefined => own.find((a) => a.local === s)?.tag;
  const turned = new Set<string>([target, ...(target === "val" ? latinCopies(tagOf("val"), tagOf) : [])]);
  const kept = own.filter((a) => !turned.has(a.local));
  const set =
    tag === null
      ? []
      : [...turned].map((s) => ({ local: s, text: ` ${w.el(s)}="${escapeAttribute(tag)}"` }));
  const rank = (a: { readonly local: string }): number => {
    const at = LANGUAGE_SLOTS.findIndex((x) => x === a.local);
    return at < 0 ? LANGUAGE_SLOTS.length : at;
  };
  const all = [...kept, ...set].sort((a, b) => rank(a) - rank(b));
  const rest = items.filter((x) => x.name !== "w:lang");
  return all.length === 0
    ? rest
    : [...rest, { name: "w:lang", xml: `<${w.el("lang")}${all.map((a) => a.text).join("")}/>` }];
}

/**
 * Run property elements `base` with `f` applied, in schema order. `text`: the run's, which says the slots of w:rFonts
 * its letters are drawn with and the one of w:lang that checks it; null where no words tell.
 */
export function withFormat(
  w: ReturnType<typeof wAt>,
  base: readonly { readonly name: string; readonly xml: string }[],
  f: RunFormat,
  text: string | null = null,
): string {
  let items = [...base];
  for (const [name, xml] of markElements(w, f)) {
    items = items.filter((x) => x.name !== name);
    if (xml !== null) items.push({ name, xml });
  }
  if (f.font !== undefined || f.fonts !== undefined) items = withFonts(w, items, f, text);
  if (f.leftward !== undefined || items.some((x) => x.name === "w:rtl")) items = turnedItems(w, items, f);
  if (f.slots !== undefined) items = withSlots(w, items, f.slots);
  if (f.language !== undefined) items = withLanguage(w, items, f.language, textSlot(text ?? ""));
  // Each known element at its schema place; an unknown one keeps the place of the known element before it.
  const rank = new Map<number, number>();
  let last = -1;
  items.forEach((x, k) => {
    const at = RPR_ORDER.indexOf(x.name);
    if (at >= 0) last = at;
    rank.set(k, at >= 0 ? at : last + 0.5);
  });
  return items
    .map((x, k) => ({ x, r: rank.get(k) ?? 0, k }))
    .sort((a, b) => a.r - b.r || a.k - b.k)
    .map((e) => e.x.xml)
    .join("");
}

/** One run's rewrite: its content split at `cuts`, each cut's content under that cut's new w:rPr markup. */
export interface RunRewrite {
  readonly run: number;
  readonly cuts: readonly { readonly from: number; readonly to: number; readonly rPr: string }[];
}

/**
 * The new w:rPr element for a run's formatted part: its properties as `f` sets them, with the change recorded, or for
 * a direct save under a pending change of the author's own as it is (savedProperties).
 */
export function formattedRunProps(
  n: Named,
  run: number,
  f: RunFormat,
  ids: RevisionIds,
  stamp: TurnStamp,
  direct: boolean,
  text?: string,
): PropertyWrite {
  return savedProperties(direct, n, run, "w:rPr", nextRunProps(n, run, f, text), ids, stamp);
}

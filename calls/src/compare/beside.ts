// What two files differ in beside their lines' words and looks: the pages of the last section, which no line ends, and
// the styles that lines of both files have.
import {
  builtinNamed,
  DEFAULTS,
  keyOf,
  pagesLook,
  paragraphStyleName,
  sectionProps,
  sideSaid,
  styleLooks,
  turnsOf,
  turnsSaid,
  viewOf,
  type Look,
  type StyleDef,
  type Turn,
} from "@agentic-office/service/core";
import type { Layout } from "../layout.ts";
import type { SaidChange } from "../changes.ts";
import { sameMeaning } from "./units.ts";

/** A change of what is on no line, by the values that differ. */
const ofNoLine = (kind: "pages" | "style", part: SaidChange["part"], name: string, turns: readonly Turn[]): SaidChange => {
  const lead = kind === "style" ? `${name}: ` : "";
  return {
    kind,
    part,
    line: null,
    para: null,
    partName: null,
    at: null,
    oldLine: null,
    oldPara: null,
    oldPartName: null,
    oldAt: null,
    was: `${lead}${sideSaid(turns, "was")}`,
    now: `${lead}${sideSaid(turns, "now")}`,
    what: turnsSaid(turns),
    revisions: [],
  };
};

/** The last section's page with nothing in it that differs, for a tracked change that is told all the same. */
export const PAGE: SaidChange = ofNoLine("pages", "body", "last", []);

function lastPages({ doc }: Layout): Look | null {
  const { wdoc } = viewOf(doc);
  const story = wdoc.stories.find((s) => s.scope === "body");
  const sect = story === undefined ? undefined : sectionProps(story.named).at(-1);
  return story === undefined || sect === undefined ? null : pagesLook({ doc, wdoc, story }, sect);
}

/** By a style's name, the values that the two files' definitions of it differ in. */
export type StyleTurns = ReadonlyMap<string, readonly Turn[]>;
export function styleTurns(before: Layout, after: Layout): StyleTurns {
  if (sameMeaning(before, after)) return new Map();
  const [old, now] = [styleLooks(before.doc, viewOf(before.doc).wdoc), styleLooks(after.doc, viewOf(after.doc).wdoc)];
  const all = [...old].flatMap(([name, look]) => {
    const other = now.get(name);
    return other === undefined || keyOf(other) === keyOf(look) ? [] : [[name, turnsOf(look, other)] as const];
  });
  // What the defaults have otherwise every style on them has too.
  const under = all.find(([name]) => name === DEFAULTS)?.[1] ?? [];
  const own = (t: Turn): boolean => !under.some((d) => d.name === t.name && d.was === t.was && d.now === t.now);
  return new Map(all.map(([name, turns]) => [name, name === DEFAULTS ? turns : turns.filter(own)] as const));
}

/** A change of a style, by its name. */
interface OfStyle {
  readonly name: string;
  readonly change: SaidChange;
}
/** The names of the styles that the paragraphs and tables of a file have, those in cells too. */
function styledIn({ doc }: Layout): ReadonlySet<string> {
  const { stories, wdoc } = viewOf(doc);
  const nameOf = (id: string | null): string => paragraphStyleName(wdoc.sheet, id);
  return new Set(stories.flatMap((s) => s.blocks.flatMap((b) => (b.source.k === "p" ? [nameOf(b.source.para.styleId)] : b.body.k === "table" ? [b.body.style] : []))));
}

/** The styles of `styles` that text of either file has. */
function styleChanges(before: Layout, after: Layout, styles: StyleTurns): OfStyle[] {
  if (styles.size === 0) return [];
  const [was, now] = [styledIn(before), styledIn(after)];
  return [...styles]
    .filter(([name, turns]) => turns.length > 0 && (name === DEFAULTS || was.has(name) || now.has(name)))
    .map(([name, turns]) => ({ name, change: ofNoLine("style", null, name, turns) }));
}

/** Word's own that come along with what is drawn in them, as a list of contents, a header or a note. */
const ALONG = /^(?:normal|header|footer|caption|toc (?:\d|heading)|table of figures|(?:footnote|endnote|comment|balloon) (?:text|subject)|list paragraph)$/iu;

/**
 * The paragraph styles that one of the files alone defines: the document's own, and Word's where no line shows them, less
 * those that come along with what is made. Each is told by what it has otherwise than the style it is based on.
 */
function newStyles(before: Layout, after: Layout): OfStyle[] {
  const [old, now] = [before, after].map((l) => viewOf(l.doc).wdoc.sheet.byId) as [Sheet, Sheet];
  if (old === now) return [];
  const only = (one: Sheet, other: Sheet, layout: Layout, side: "was" | "now"): OfStyle[] => {
    const apart = [...one.values()].filter((s) => s.type === "paragraph" && !other.has(s.id));
    if (apart.length === 0) return [];
    const { doc } = layout;
    const { wdoc } = viewOf(doc);
    const [looks, shown] = [styleLooks(doc, wdoc), styledIn(layout)];
    return apart.flatMap((s): OfStyle[] => {
      const name = paragraphStyleName(wdoc.sheet, s.id);
      if (ALONG.test(name) || (builtinNamed(name, "paragraph") !== null && shown.has(name))) return [];
      const base = paragraphStyleName(wdoc.sheet, s.basedOn);
      const own = turnsSaid(turnsOf(looks.get(s.basedOn === null ? DEFAULTS : base) ?? new Map(), looks.get(name) ?? new Map()));
      const what = [...(s.basedOn === null ? [] : [`based on ${base}`]), ...(own === "" ? [] : [own])].join(" · ");
      return [{ name, change: { ...ofNoLine("style", null, name, []), was: null, now: null, [side]: name, what } }];
    });
  };
  return [...only(old, now, before, "was"), ...only(now, old, after, "now")];
}
type Sheet = ReadonlyMap<string, StyleDef>;

/** What differs in the pages of the last section. How far a header stands from the edge is no change where one is new. */
export function lastPageChange(before: Layout, after: Layout): SaidChange | null {
  const [p, q] = [lastPages(before), lastPages(after)];
  if (p === null || q === null || keyOf(p) === keyOf(q)) return null;
  const turns = turnsOf(p, q).filter((t) => !/^(?:header|footer) from the edge$/u.test(t.name) || (t.was !== null && t.now !== null));
  return turns.length === 0 ? null : ofNoLine("pages", "body", "last", turns);
}

/** `news`: the styles that only one of the files has are told too. */
export const stylesBeside = (before: Layout, after: Layout, styles: StyleTurns, news: boolean): OfStyle[] => [
  ...styleChanges(before, after, styles),
  ...(news ? newStyles(before, after) : []),
];

/** `changes` with `more` among them, each where its line stands in the newer file, and those of no line at the end. */
export function among(changes: readonly SaidChange[], more: readonly SaidChange[], { lines }: Layout): SaidChange[] {
  if (more.length === 0) return [...changes];
  const at = new Map(lines.map((l, k) => [l.line as string, k] as const));
  const placeOf = (c: SaidChange): number | undefined => (c.line === null ? Number.POSITIVE_INFINITY : c.kind === "removed" ? undefined : at.get(c.line));
  const out = [...changes];
  for (const c of more) {
    const place = placeOf(c) ?? Number.POSITIVE_INFINITY;
    const next = out.findIndex((x) => (placeOf(x) ?? -1) > place);
    if (next < 0) out.push(c);
    else out.splice(next, 0, c);
  }
  return out;
}

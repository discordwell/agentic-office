// What two files differ in beside their lines' words and looks: the pages of the last section, which no line ends, and
// the styles that lines of both files have.
import {
  DEFAULTS,
  keyOf,
  pagesLook,
  sectionProps,
  sideSaid,
  styleLooks,
  turnsOf,
  turnsSaid,
  viewOf,
  type Look,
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
    oldAt: null,
    was: `${lead}${sideSaid(turns, "was")}`,
    now: `${lead}${sideSaid(turns, "now")}`,
    what: turnsSaid(turns),
    revisions: [],
  };
};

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

/** The styles of `styles` that text of either file has. */
function styleChanges(before: Layout, after: Layout, styles: StyleTurns): SaidChange[] {
  if (styles.size === 0) return [];
  const used = new Set([before, after].flatMap((l) => viewOf(l.doc).stories.flatMap((s) => s.blocks.flatMap((b) => (b.body.k === "text" || b.body.k === "table" ? [b.body.style] : [])))));
  return [...styles].filter(([name, turns]) => turns.length > 0 && (name === DEFAULTS || used.has(name))).map(([name, turns]) => ofNoLine("style", null, name, turns));
}

export function changesBeside(before: Layout, after: Layout, styles: StyleTurns): SaidChange[] {
  const [p, q] = [lastPages(before), lastPages(after)];
  const turned = p === null || q === null ? [] : turnsOf(p, q);
  const pages = turned.length === 0 ? [] : [ofNoLine("pages", "body", "last", turned)];
  return [...pages, ...styleChanges(before, after, styles)];
}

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

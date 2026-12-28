// A small Word file of some lines of a long one: whole paragraphs, tables and controls, as they look and read there.
// Their markup stays as it is, and so do the ids by which it names a list, a note, a comment, a picture or a link, so that
// a block of the cut can stand for the one in the long file. The parts that serve the whole file keep what the lines reach.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { PartName, StoryScope } from "@agentic-office/types";
import { markupAt } from "../constructs/xml.ts";
import { PartPlan } from "../deck-write/parts.ts";
import { boundData } from "../join/links.ts";
import { namedXml } from "../join/parts.ts";
import { first, placed, Source, type Item } from "../join/source.ts";
import { asDocument } from "../join/stays.ts";
import { packagePart, partKey, relationshipsOf, savePackage, type Relationship } from "../opc/index.ts";
import { viewSteps, type CountedItem, type StoryView } from "../projection/index.ts";
import { PPR_ORDER } from "../revisions/write/para.ts";
import { styleParaProps, type StyleSheet } from "../styles/index.ts";
import { attr, child, children, namedPart, placesOf, relTypeIs, wVal, type Named, type Story } from "../wml/index.ts";
import { attributesOf, elementRange, localName, spliceXml, type XmlSplice } from "../xml/index.ts";
import type { Asked } from "./asked.ts";
import { besideOf, type LineBeside } from "./found.ts";
import { CutLists, type CutItem, type MoreList } from "./lists.ts";
import { numberingText } from "./numbering.ts";
import { type Along, fontsNamed, goneSplices, Reached, without } from "./reached.ts";
import { CutSections } from "./sections.ts";
import { CutStory, type PlacedUnit } from "./story.ts";
import { bodyOf, elementsOf, noteRound, paragraphsBefore, Units, type Unit } from "./units.ts";

/** A unit of the cut, by its element in its story, and where its paragraphs stand. */
export interface CutPlace extends PlacedUnit {
  readonly scope: StoryScope;
  readonly part: PartName;
  /** It was not asked for: it stands beside the first line or the last. */
  readonly shown?: true;
}
export type CutOutcome =
  | {
      readonly ok: true;
      readonly bytes: Uint8Array;
      readonly places: readonly CutPlace[];
      /** The lists the cut has beside those of the file. */
      readonly lists: readonly MoreList[];
      /** The section of the file, from 0, that each of the cut's is; null for one of the cut's own. */
      readonly sections: readonly (number | null)[];
      /** The lines of the file beside those of the cut, by which these are found again. */
      readonly beside: readonly LineBeside[];
      /** Notes stand between two that the cut has in one section, so the second has another number there. */
      readonly notesApart: boolean;
      /** The styles asked for by names that the file has not. */
      readonly unknown: readonly string[];
    }
  | { readonly ok: false; readonly refusal: PackageRefusal };

/** The parts that serve the whole file, by their relationship from the body's; any other comes where markup names it. */
const SERVE = ["styles", "settings", "theme", "fontTable", "numbering", "footnotes", "endnotes", "people"] as const;
const COMMENTS = ["comments", "commentsExtended", "commentsIds", "commentsExtensible"] as const;
/** The properties of the whole file, which its fields may show. */
const OF_THE_FILE = /\/(?:officeDocument|core-properties|(?:extended|custom)-?[pP]roperties)$/u;
/** The titles of a file's headings, which its properties list. */
const TITLES = /[:}](?:HeadingPairs|TitlesOfParts)$/u;
const NOTES = { fn: "w:footnoteReference", en: "w:endnoteReference" } as const;
const isNotes = (scope: StoryScope): scope is "fn" | "en" => scope === "fn" || scope === "en";

/** `counts`: what the paragraphs of the body count in their lists, by their element, where `doc` has not all of them. */
export const cutDocument = (doc: OpenDocument, asked: readonly Asked[], along?: Along, counts?: ReadonlyMap<number, CountedItem>): CutOutcome => atOnce(cutSteps(doc, asked, along, counts));

/** As cutDocument, in steps. */
export function* cutSteps(doc: OpenDocument, asked: readonly Asked[], along: Along = {}, counts?: ReadonlyMap<number, CountedItem>): Steps<CutOutcome> {
  const view = yield* viewSteps(doc);
  const { wdoc } = view;
  const stories = new Map(wdoc.stories.map((s) => [s.scope, s] as const));
  const blocksOf = (scope: StoryScope): StoryView | undefined => view.stories.find((s) => s.scope === scope);
  const body = stories.get("body");
  if (body === undefined) return { ok: false, refusal: { reason: "missing_part", detail: "the document has no body" } };
  const main = body.part;
  const rels = relationshipsOf(doc, main);

  const alone = unitsOf(asked, stories, blocksOf, body);
  const beside = along.beside === true ? linesBeside(body.named, alone.inBody) : [];
  const { inBody, heads, notes: named } = beside.length === 0 ? alone : unitsOf([...asked, ...beside.map((el) => ({ scope: "body" as const, el }))], stories, blocksOf, body);
  const plan = new PartPlan(doc);
  const texts = new Map<PartName, string>();
  const places: CutPlace[] = [];
  const lists = new CutLists(wdoc.numbering, wdoc.sheet);
  const listed = (story: Story, elements: readonly number[]): XmlSplice[] => {
    const counted = (story === body ? counts : undefined) ?? blocksOf(story.scope)?.counted;
    const waiting = asked.flatMap((a) => (a.scope === story.scope && a.item !== undefined ? [[a.el, a.item] as const] : []));
    const items = itemsIn(waiting.length === 0 ? counted : new Map([...(counted ?? []), ...waiting].sort(([p], [q]) => p - q)), story.named, elements);
    const moved = lists.story(items);
    return items.flatMap((x) => (moved.has(x.el) ? inList(story.named, x, moved.get(x.el) ?? 0, wdoc.sheet) : []));
  };
  const sourceOf = (story: Story, elements: readonly number[]): Source => {
    const source = new Source(story.named);
    source.add(listed(story, elements));
    return source;
  };
  const written = (story: Story, root: number, text: string, some: readonly PlacedUnit[]): void => {
    const { t } = story.named;
    const [from, to] = [t.start[root + 1] ?? 0, t.start[t.pair[root] ?? root] ?? 0];
    texts.set(story.part, `${t.source.slice(0, from)}${text}${t.source.slice(to)}`);
    places.push(...some.map((p) => ({ ...p, scope: story.scope, part: story.part, ...(story === body && p.elements.some((el) => beside.includes(el)) ? { shown: true as const } : {}) })));
  };

  const source = sourceOf(body, elementsOf(inBody));
  const settings = namedPart(doc, rels.find((r) => relTypeIs(r.type, "settings"))?.part ?? null);
  const asBody = { n: body.named, body: bodyOf(body.named), elements: elementsOf(inBody), rels, settings };
  const sections = new CutSections({ ...asBody, heads: new Set(heads.map((h) => partKey(h.story.part))) }, source);
  const own = new CutStory(body.named, bodyOf(body.named), source, inBody);
  yield;
  const last = sections.write(own);
  yield;
  written(body, bodyOf(body.named), `${own.text()}${last}`, own.placed);
  // What a later section shows in the place of a header asked for comes whole.
  const stand = wdoc.stories.flatMap((story) => {
    if (!sections.shown.has(partKey(story.part)) || heads.some((h) => h.story === story)) return [];
    const [units, blocks] = [new Units(story.named, blocksOf(story.scope) as StoryView), story.blocks];
    for (const b of blocks) units.take(b.at);
    return [{ story, units: units.all() }];
  });
  for (const { story, units } of [...heads, ...stand]) {
    const head = new CutStory(story.named, story.named.t.root, sourceOf(story, elementsOf(units)), units);
    head.blocks(story.named.t.root);
    written(story, story.named.t.root, head.text(), head.placed);
  }

  yield;
  // The notes and the comments the lines have, each part as it is without the others.
  const made = new Map([...texts].map(([name, text]) => [name, namedXml(text)] as const));
  const partly = (name: PartName, n: Named, keep: (c: number) => boolean, more: readonly XmlSplice[] = []): void => {
    const text = spliceXml(n.t.source, [...goneSplices(n, (c) => !keep(c)), ...more]);
    texts.set(name, text);
    made.set(name, namedXml(text));
  };
  for (const scope of ["fn", "en"] as const) {
    for (const n of made.values()) n.name.forEach((name, i) => (name === NOTES[scope] ? named[scope].add(attr(n, i, "w", "id") ?? "") : undefined));
    const notes = stories.get(scope);
    if (notes === undefined) continue;
    const { named: n } = notes;
    const has = (c: number): boolean => named[scope].has(attr(n, c, "w", "id") ?? "");
    const kept = children(n, n.t.root).filter((c) => has(c) || (attr(n, c, "w", "type") ?? "normal") !== "normal");
    partly(notes.part, n, (c) => kept.includes(c), listed(notes, kept));
    places.push(...keptPlaces(n, kept, has).map((p) => ({ ...p, scope, part: notes.part })));
  }
  const comment = new Set<string>();
  for (const n of made.values()) n.name.forEach((name, i) => (name.startsWith("w:comment") ? comment.add(attr(n, i, "w", "id") ?? "") : undefined));
  // A thread comes whole.
  for (let had = -1; had !== comment.size;) {
    had = comment.size;
    for (const { id, replyTo } of wdoc.comments.values()) if (replyTo !== null && (comment.has(replyTo) || comment.has(id))) comment.add(replyTo).add(id);
  }
  const comments = stories.get("cmt");
  if (comments !== undefined && comment.size > 0) {
    partly(comments.part, comments.named, (c) => comment.has(attr(comments.named, c, "w", "id") ?? ""));
    const some = [...wdoc.comments.values()].filter((c) => comment.has(c.id));
    const [paras, durable] = [new Set(some.map((c) => c.paraId)), new Set(some.flatMap((c) => c.durableId?.toUpperCase() ?? []))];
    for (const r of rels) {
      const x = COMMENTS.slice(1).some((kind) => relTypeIs(r.type, kind)) ? namedPart(doc, r.part) : null;
      if (x === null || r.part === null) continue;
      const about = (c: number, local: string, ids: ReadonlySet<string>): boolean => ids.has((attr(x, c, x.name[c]?.split(":")[0] ?? "", local) ?? "").toUpperCase());
      texts.set(r.part, without(x, (c) => (relTypeIs(r.type, "commentsExtensible") ? about(c, "durableId", durable) : about(c, "paraId", paras))));
    }
  }

  yield;
  // What the lines reach of the parts that serve the whole file.
  const part = (kind: (typeof SERVE)[number]): { readonly name: PartName; readonly n: Named } | null => {
    const name = rels.find((r) => relTypeIs(r.type, kind))?.part ?? null;
    const n = namedPart(doc, name);
    return name === null || n === null ? null : { name, n };
  };
  const [sheet, numbering, fonts, theme] = [part("styles"), part("numbering"), part("fontTable"), part("theme")];
  const reached = new Reached(sheet?.n ?? null, numbering?.n ?? null, wdoc.numbering);
  for (const n of made.values()) reached.from({ n, elements: [n.t.root] });
  const unknown = reached.along(along);
  // The styles that the settings give what names none.
  for (const name of ["w:defaultTableStyle", "w:clickAndTypeStyle"]) if (settings !== null) reached.style(wVal(settings, child(settings, settings.t.root, name)) ?? "");
  if (sheet !== null) texts.set(sheet.name, reached.sheetText() ?? "");
  if (numbering !== null) texts.set(numbering.name, numberingText(numbering.n, lists, reached));
  if (fonts !== null) {
    const used = fontsNamed([...texts.values(), theme?.n.t.source ?? ""]);
    texts.set(fonts.name, without(fonts.n, (c) => fonts.n.name[c] !== "w:font" || used.has((attr(fonts.n, c, "w", "name") ?? "").toLowerCase())));
  }

  if (settings !== null && sections.shown.size === 0) {
    const name = rels.find((r) => relTypeIs(r.type, "settings"))?.part ?? null;
    const text = without(settings, (c) => settings.name[c] !== "w:evenAndOddHeaders");
    if (name !== null && text !== settings.t.source) texts.set(name, text);
  }

  yield;
  // Only what the small file names, or is served by, stays related; what nothing leads to any more goes.
  const bound = boundData(doc, [...made.values()]);
  const serves = (r: Relationship): boolean =>
    SERVE.some((kind) => relTypeIs(r.type, kind)) ||
    (comment.size > 0 && COMMENTS.some((kind) => relTypeIs(r.type, kind))) ||
    (r.part !== null && bound.includes(r.part));
  for (const [name, text] of texts) {
    const n = made.get(name);
    const own = n === undefined ? null : relationsIn(n);
    const names = (id: string): boolean => own?.has(id) ?? (text.includes(`"${id}"`) || text.includes(`'${id}'`));
    // The part of a note with a comment in it leads to the comments as the body does.
    const hasRemark = n !== undefined && placesOf(n, "w:commentReference").length > 0;
    for (const r of relationshipsOf(doc, name)) if (!names(r.id) && !(name === main && serves(r)) && !(hasRemark && relTypeIs(r.type, "comments"))) plan.unrelate(name, r.id);
  }
  for (const r of relationshipsOf(doc, null)) {
    if (!OF_THE_FILE.test(r.type)) plan.unrelate(null, r.id);
    const n = r.part === main ? null : namedPart(doc, r.part);
    if (n !== null && r.part !== null && n.name.some((x) => TITLES.test(x))) texts.set(r.part, without(n, (c) => !TITLES.test(n.name[c] ?? "")));
  }
  for (const [name, text] of texts) if (packagePart(doc, name) !== undefined) plan.reshape(name, () => text);
  yield;
  const reduced = plan.build(true);
  yield;
  const built = reduced.ok ? asDocument(reduced.doc) : reduced;
  if (!built.ok) return built;
  const known = [...Map.groupBy(places, (p) => p.part)].flatMap(([name, own]) => {
    const n = namedPart(doc, name);
    return n === null ? [] : besideOf(n, name, own);
  });
  return { ok: true, bytes: savePackage(built.doc), places, lists: lists.more, sections: sections.written, beside: known, notesApart: sections.gap, unknown };
}

/** The paragraph of the body right before the first of these units, and the one right after the last; a table there is none. */
function linesBeside(n: Named, units: readonly Unit[]): number[] {
  const all = children(n, bodyOf(n)).filter((el) => ["w:p", "w:tbl", "w:sdt"].includes(n.name[el] ?? ""));
  const [first, last] = [units[0]?.el, units.at(-1)?.el];
  if (first === undefined || last === undefined) return [];
  const holds = (el: number, unit: number): boolean => el <= unit && unit <= (n.t.pair[el] ?? el);
  const [from, to] = [all.findIndex((el) => holds(el, first)), all.findIndex((el) => holds(el, last))];
  return [all[from - 1], to < 0 ? undefined : all[to + 1]].flatMap((el) => (el !== undefined && n.name[el] === "w:p" ? [el] : []));
}

/** The units of the lines asked for: those of the body, those of each header and footer, and the ids of the notes asked for. */
function unitsOf(
  asked: readonly Asked[],
  stories: ReadonlyMap<StoryScope, Story>,
  blocksOf: (scope: StoryScope) => StoryView | undefined,
  body: Story,
): {
  readonly inBody: readonly Unit[];
  readonly heads: readonly { readonly story: Story; readonly units: readonly Unit[] }[];
  readonly notes: Readonly<Record<"fn" | "en", Set<string>>>;
} {
  const notes = { fn: new Set<string>(), en: new Set<string>() };
  const all = new Map<StoryScope, Units>();
  const take = (scope: StoryScope, el: number): void => {
    const [story, blocks] = [stories.get(scope), blocksOf(scope)];
    if (story === undefined || blocks === undefined) return;
    const units = all.get(scope) ?? new Units(story.named, blocks);
    all.set(scope, units);
    units.take(el);
  };
  for (const { scope, el } of asked) {
    const n = stories.get(scope)?.named;
    if (n === undefined) continue;
    if (!isNotes(scope)) {
      take(scope, el);
      continue;
    }
    // A note comes with the lines its mark is on.
    const id = attr(n, noteRound(n, el), "w", "id") ?? "";
    notes[scope].add(id);
    body.named.name.forEach((name, i) => {
      if (name === NOTES[scope] && attr(body.named, i, "w", "id") === id) take("body", i);
    });
  }
  const heads = [...all].flatMap(([scope, units]) => {
    const story = stories.get(scope);
    return story === undefined || scope === "body" ? [] : [{ story, units: units.all() }];
  });
  return { inBody: all.get("body")?.all() ?? [], heads, notes };
}

/** The ids of the relationships that a part's markup names. */
function relationsIn(n: Named): ReadonlySet<string> {
  const out = new Set<string>();
  n.name.forEach((name, i) => {
    if (name === "") return;
    for (const a of attributesOf(n.t, i)) {
      const colon = a.name.indexOf(":");
      if (colon >= 0 && n.scope[i]?.get(a.name.slice(0, colon)) === "r") out.add(a.raw);
      // A diagram's data names its drawing by the id that the part which shows the diagram has for it.
      if (localName(a.name) === "relId") out.add(a.raw);
    }
  });
  return out;
}

/** The paragraphs of a story that lists number, among those of `elements`. */
function itemsIn(counted: ReadonlyMap<number, CountedItem> | undefined, n: Named, elements: readonly number[]): CutItem[] {
  let k = 0;
  return [...(counted ?? [])].flatMap(([el, item]) => {
    while (k < elements.length && (n.t.pair[elements[k] ?? 0] ?? 0) < el) k++;
    return (elements[k] ?? Number.POSITIVE_INFINITY) > el ? [] : [{ el, ...item }];
  });
}

/** The splices that make a paragraph an item of another list, with the indent it had. */
function inList(n: Named, { el, level }: CutItem, numId: number, sheet: StyleSheet): XmlSplice[] {
  const m = markupAt(n, el);
  const pPr = child(n, el, "w:pPr");
  const numPr = child(n, pPr, "w:numPr");
  const xml = `<${m.w.el("numPr")}>${m.tag("ilvl", [["w:val", `${level}`]], true)}${m.tag("numId", [["w:val", `${numId}`]], true)}</${m.w.el("numPr")}>`;
  if (numPr >= 0 && child(n, numPr, "w:numId") >= 0) return [{ ...elementRange(n.t, numPr), text: xml }];
  // A list of the paragraph's own indents it, where its style's list leaves that to the style.
  const { left, first: line } = styleParaProps(sheet, wVal(n, child(n, pPr, "w:pStyle")) ?? sheet.defaultParagraph);
  const ind = [
    ...(left === undefined ? [] : [["w:left", `${left}`] as const]),
    ...(line === undefined ? [] : [line < 0 ? (["w:hanging", `${-line}`] as const) : (["w:firstLine", `${line}`] as const)]),
  ];
  const items: Item[] = [
    { name: "w:numPr", xml },
    ...(ind.length === 0 || child(n, pPr, "w:ind") >= 0 ? [] : [{ name: "w:ind", xml: m.tag("ind", ind, true) }]),
  ];
  if (pPr < 0) return [first(n, el, `<${m.w.el("pPr")}>${items.map((x) => x.xml).join("")}</${m.w.el("pPr")}>`)];
  if (numPr < 0) return placed(n, pPr, children(n, pPr), items, PPR_ORDER);
  return [{ ...elementRange(n.t, numPr), text: xml }, ...placed(n, pPr, children(n, pPr), items.slice(1), PPR_ORDER)];
}

/** Where the notes kept stand in their part, of the file and of the cut. */
function keptPlaces(n: Named, kept: readonly number[], has: (c: number) => boolean): PlacedUnit[] {
  const before = paragraphsBefore(n);
  let cutAt = 0;
  return kept.flatMap((el) => {
    const [at, end] = [before[el] ?? 0, before[(n.t.pair[el] ?? el) + 1] ?? 0];
    const one = { elements: [el], at, count: end - at, cutAt };
    cutAt += end - at;
    return has(el) ? [one] : [];
  });
}

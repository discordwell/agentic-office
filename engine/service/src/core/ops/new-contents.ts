// A new list of contents (NewBlock.contents) as Word's own command makes one: of the headings, the TOC field in a content
// control of its gallery; of the captions of one label, the field in paragraphs of the text. Its entries are those the
// field collects from the draft, each in its level's style, a link to a bookmark on its heading. No layout is made here,
// so the field of an entry's page number has no result, and the list's own field is marked as out of date (w:dirty), at
// which Word asks on opening whether to update it, and updates it alone.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, MarkSpan, NewContents } from "@agentic-office/types";
import { wantedEntries, type Entry } from "../contents/entries.ts";
import { tocSwitches, type TocField } from "../contents/fields.ts";
import { contentsHeld, contentsIn, heldFor } from "../contents/held.ts";
import { bookmarksByPara, contentsLinks } from "../contents/links.ts";
import { replaceParts } from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { endsContainer } from "../revisions/write/blocks.ts";
import { RevisionIds } from "../revisions/write/ids.ts";
import { insertedControl, wAt, type W } from "../revisions/write/xml.ts";
import type { Definition } from "../styles/define.ts";
import { effectiveProps, styleHeadingLevel, styleNumbering, styleParaProps, styleStops, type StyleSheet } from "../styles/index.ts";
import { attr, type Named } from "../wml/index.ts";
import { elementRange, escapeAttribute, spliceXml, TOKEN } from "../xml/index.ts";
import { captionLabels, labelledAs } from "./caption-copy.ts";
import { ContentsMarks, freeId, tocStyle } from "./contents.ts";
import type { NewPara } from "./contents-lines.ts";
import { entryRuns, mark, opened } from "./contents-runs.ts";
import { paragraphXml, type Hand, type NewMark } from "./contents-written.ts";
import { withStyle } from "./first-use.ts";
import type { NewLines, NewParagraph } from "./insert.ts";
import { wordsXml } from "./new-caption.ts";
import { textAt } from "./table-page.ts";
import { found, refuse, type Context, type Found, type Target } from "./targets.ts";

/** Where a new list or caption goes: beside element `at`, by the batch's op `index`. */
export interface ListSpot {
  readonly where: "before" | "after";
  readonly index: number;
  readonly at: number;
}
type Listed = Pick<Extract<RefusalReason, { code: "contents_refused" }>, "list" | "left" | "lines">;
type Why = "place" | "no_heading" | "no_caption" | "listed";

const refused = <T>(c: Context, t: Target, why: Why, has: Listed = { list: null, left: null, lines: [] }): Found<T> =>
  refuse({ code: "contents_refused", anchor: t.anchor, why, ...has, labels: captionLabels(bodyOf(c)) });

const bodyOf = (c: Context) => c.wdoc.stories.find((s) => s.scope === "body");

/** The body's part where the place is one of its own, in no table, control or field that runs over paragraphs. */
export function placeOfList(c: Context, t: Target, { where, at }: ListSpot): Found<Named> {
  const n = bodyOf(c)?.named;
  if (n === undefined || t.block.scope !== "body" || n.name[n.t.parent[at] ?? -1] !== "w:body") return refused(c, t, "place");
  let depth = 0;
  const stop = where === "after" ? (n.t.pair[at] ?? at) : at;
  for (let i = 0; i < stop; i++) {
    if (n.name[i] !== "w:fldChar" || n.t.kind[i] === TOKEN.end) continue;
    const type = attr(n, i, "w", "fldCharType");
    depth += type === "begin" ? 1 : type === "end" ? -1 : 0;
  }
  return depth > 0 ? refused(c, t, "place") : found(n);
}

/** The field a new list is, before it is in the file. */
function fieldOf(n: Named, instr: string): TocField {
  const { switches } = tocSwitches(instr);
  const none = { begin: -1, separate: -1, end: -1, before: "", after: "", unsupported: null, alone: true };
  return { ...none, instr, switches, paras: [], entries: [], under: [], part: { from: 0, to: n.t.count } };
}

/** A list that collects what `f` does, whatever else its switches ask; null for none. */
function listedAs(c: Context, f: TocField): Listed | null {
  const [story, bound] = [bodyOf(c), c.bound.stories.find((s) => s.story.scope === "body")];
  if (story === undefined || bound === undefined) return null;
  const { blocks } = bound.story;
  const fields = contentsIn(story, c.wdoc.sheet, blocks);
  const same = fields.find(
    ({ switches: s }) => s.bookmark === null && s.captions === f.switches.captions && (s.captions !== null || s.levels !== null || s.outline),
  );
  if (same === undefined) return null;
  /** The blocks with lines of their own that hold one of these places. */
  const holding = (places: readonly number[]): AnchorId[] =>
    blocks.flatMap(({ source: s, kind, path }, k) => {
      const el = s.k === "p" ? s.para.at : s.k === "sdt" ? s.sdt.at : s.k === "row" && kind === "row" ? s.row.at : -1;
      const anchor = path.length === (s.k === "row" ? 2 : 1) ? bound.anchors[k] : undefined;
      return anchor !== undefined && places.some((x) => el <= x && x < (story.named.t.pair[el] ?? 0)) ? [anchor] : [];
    });
  return {
    list: holding([same.begin])[0] ?? null,
    left: same.unsupported ?? heldFor(contentsHeld(c.state.doc), same, fields).off,
    lines: same.alone ? holding(same.paras.map((p) => p.at)) : [],
  };
}

/** The file's style for a line over such a list, or Word's: as Heading 1, but no heading itself and with no number. */
function titleStyle(sheet: StyleSheet, defines: Definition[]): string {
  const named = (name: string): string | undefined => [...sheet.byId].find(([, s]) => s.name?.toLowerCase() === name)?.[0];
  const own = named("toc heading");
  if (own !== undefined) return own;
  const id = freeId(sheet, "TOCHeading");
  const base = [...sheet.byId.keys()].find((x) => styleHeadingLevel(sheet, x) === 1 && x === named("heading 1")) ?? sheet.defaultParagraph;
  const heading = base !== null && base !== sheet.defaultParagraph;
  const next = sheet.defaultParagraph === null ? "" : `<w:next w:val="${escapeAttribute(sheet.defaultParagraph, '"')}"/>`;
  const based = base === null ? "" : `<w:basedOn w:val="${escapeAttribute(base, '"')}"/>`;
  const bare = heading ? '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>' : '<w:keepNext/><w:spacing w:before="240" w:after="120"/>';
  const face = heading ? "" : '<w:rPr><w:b/><w:bCs/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>';
  defines.push({
    k: "style",
    id,
    xml: `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="TOC Heading"/>${based}${next}<w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:qFormat/><w:pPr>${bare}<w:outlineLvl w:val="9"/></w:pPr>${face}</w:style>`,
  });
  return id;
}

/** The line over a list. It takes no number, which every heading after it would count on from. */
function titleOf(sheet: StyleSheet, n: Named, w: W, { text, marks }: Parameters<typeof newContents>[3], defines: Definition[]): NewPara {
  const id = titleStyle(sheet, defines);
  const now = withStyles(sheet, defines);
  const numbered = (styleNumbering(now, id)?.numId ?? 0) !== 0;
  const bare = numbered ? `<${w.el("numPr")}><${w.el("ilvl")}${w.attrs({ val: "0" })}/><${w.el("numId")}${w.attrs({ val: "0" })}/></${w.el("numPr")}>` : "";
  return { pPr: `<${w.el("pStyle")}${w.attrs({ val: id })}/>${bare}`, runs: wordsXml(n, w, text, marks, { run: -1, props: effectiveProps(now, id, null, {}) }) };
}

/** The file's styles with those it gets. */
const withStyles = (sheet: StyleSheet, defines: readonly Definition[]): StyleSheet =>
  defines.reduce((x, d) => (d.k === "style" ? withStyle(x, d.id, d.xml) : x), sheet);

/** What a character of a number takes across, as a share of the letters' size. */
const FIGURE = 0.56;

/**
 * The tab stops of a level's entries that its style lacks, as Word sets them on each: one at the text's right edge with
 * dots before the page number, and one after the longest number, from the left in steps of twice the letters' size.
 */
function tabsOf(sheet: StyleSheet, w: W, style: string, entries: readonly Entry[], width: number): string {
  const stops = styleStops(sheet, style);
  const { left = 0, first = 0 } = styleParaProps(sheet, style);
  const ends = stops.some((s) => s.val === "right" || s.val === "end");
  const number = Math.max(0, ...entries.map((e) => (e.words.includes("⇥") ? e.words.indexOf("⇥") : 0)));
  const size = (Number(effectiveProps(sheet, style, null, {}).sz) || 22) * 10;
  const least = left + number * FIGURE * size + size / 2;
  const after = Math.ceil(least / (2 * size)) * 2 * size;
  const numbered = number > 0 && first >= 0 && !stops.some((s) => s.val !== "right" && s.val !== "end" && s.pos >= least);
  const stop = (attrs: Readonly<Record<string, string>>): string => `<${w.el("tab")}${w.attrs(attrs)}/>`;
  const all = [
    ...(numbered && after < width ? [stop({ val: "left", pos: `${after}` })] : []),
    ...(ends ? [] : [stop({ val: "right", leader: "dot", pos: `${width}` })]),
  ];
  return all.length === 0 ? "" : `<${w.el("tabs")}>${all.join("")}</${w.el("tabs")}>`;
}

/** An id for a new control that none of the file's has. */
function controlId(c: Context): number {
  const taken = new Set<number>();
  for (const { named: n } of c.wdoc.stories)
    for (let i = 0; i < n.t.count; i++)
      if (n.name[i] === "w:id" && n.name[n.t.parent[i] ?? -1] === "w:sdtPr") taken.add(Number(attr(n, i, "w", "val")));
  let id = 400_000_001;
  while (taken.has(id)) id++;
  return id;
}

/** Word's content control of its gallery of such lists around these paragraphs, tracked with them where they are. */
export function controlXml(w: W, { id, paras }: NonNullable<NewParagraph["control"]>, hand: Hand): string {
  const range = (xml: (open: string, close: string) => string): string => {
    if (!hand.tracked) return xml("", "");
    const [head, tail] = [insertedControl(w, hand.ids, hand.stamp)("|"), insertedControl(w, hand.ids, hand.stamp)("|")].map((x) => x.split("|"));
    return `${head?.[0]}${xml(head?.[1] ?? "", tail?.[0] ?? "")}${tail?.[1]}`;
  };
  const el = (local: string, inner: string): string => `<${w.el(local)}>${inner}</${w.el(local)}>`;
  const val = (local: string, v: string): string => `<${w.el(local)}${w.attrs({ val: v })}/>`;
  const gallery = el("docPartObj", `${val("docPartGallery", "Table of Contents")}<${w.el("docPartUnique")}/>`);
  const inside = paras.map((p) => paragraphXml(w, p, hand)).join("");
  return range((open, close) => el("sdt", `${el("sdtPr", `${val("id", `${id}`)}${gallery}`)}${el("sdtContent", `${open}${inside}${close}`)}`));
}

/** What the paragraphs show, one text each, as the file reads once they are in it. */
function shownIn(c: Context, n: Named, w: W, offset: number, paras: readonly NewPara[]): string[] {
  const hand: Hand = { ids: new RevisionIds(0), stamp: c.stamp, tracked: false };
  const part = bodyOf(c)?.part;
  const text = spliceXml(n.t.source, [{ from: offset, to: offset, text: paras.map((p) => paragraphXml(w, p, hand)).join("") }]);
  const r = part === undefined ? null : replaceParts(c.state.doc, [{ part, text }]);
  const story = r?.ok === true ? viewOf(r.doc).wdoc.stories.find((s) => s.scope === "body") : undefined;
  const blocks = r?.ok === true ? (viewOf(r.doc).stories.find((s) => s.scope === "body")?.blocks ?? []) : [];
  const from = blocks.findIndex(({ source: s }) => s.k === "p" && (story?.named.t.start[s.para.at] ?? -1) >= offset);
  return paras.map((_, k) => {
    const body = blocks[from + k]?.body;
    return body?.k === "text" ? body.text : "";
  });
}

/** The new list `asked`, the words of `title` on a line over it. */
export function newContents(
  c: Context,
  t: Target,
  asked: NewContents,
  title: { readonly text: string; readonly marks?: readonly MarkSpan[] },
  spot: ListSpot,
): Found<NewLines> {
  const place = placeOfList(c, t, spot);
  if (!place.ok) return place;
  const n = place.value;
  const story = bodyOf(c);
  const { sheet } = c.wdoc;
  const series = "captions" in asked ? labelledAs(story, asked.captions) : null;
  if ("captions" in asked && series === null) return refused(c, t, "no_caption");
  const instr = "levels" in asked ? ` TOC \\o "1-${asked.levels}" \\h \\z \\u ` : ` TOC \\h \\z \\c "${series}" `;
  const f = fieldOf(n, instr);
  const has = listedAs(c, f);
  if (has !== null) return refused(c, t, "listed", has);
  const blocks = c.bound.stories.find((s) => s.story.scope === "body")?.story.blocks ?? [];
  const { entries } = wantedEntries(f, sheet, blocks, blocks.map(() => undefined), false);
  if (entries.length === 0) return refused(c, t, series === null ? "no_heading" : "no_caption");

  const w = wAt(n.t, spot.at);
  const { width } = textAt(c, t, spot.where, spot.index);
  const defines: Definition[] = [];
  const bookmarks = bookmarksByPara(n);
  const names = new ContentsMarks(bookmarks);
  const marks: NewMark[] = [];
  const old = contentsLinks(n, f, bookmarks);
  const to = (heading: number): string => {
    const own = (bookmarks.get(heading) ?? []).find((x) => /^_Toc\d+$/iu.test(x));
    if (own !== undefined) return own;
    const name = names.of(heading);
    if (!marks.some((m) => m.para === heading)) marks.push({ para: heading, name });
    return name;
  };
  const proof = `<${w.el("noProof")}/>`;
  const look = { words: proof, tab: proof, page: `${proof}<${w.el("webHidden")}/>` };
  const levels = new Map(
    [...Map.groupBy(entries, (e) => e.level)].map(([level, of]) => {
      const style = tocStyle(sheet, f, level, defines);
      return [level, `<${w.el("pStyle")}${w.attrs({ val: style })}/>${tabsOf(withStyles(sheet, defines), w, style, of, width)}`] as const;
    }),
  );
  const paras = entries.map((e, k): NewPara => {
    const pPr = levels.get(e.level) ?? "";
    const runs = entryRuns(w, e, { ...look, pPr }, { ...old, linked: true, paged: true, blank: true, to });
    return { pPr, runs: k === 0 ? `${opened(w, instr, true)}${runs}` : runs };
  });
  const all: NewPara[] = [
    ...(title.text === "" ? [] : [titleOf(sheet, n, w, title, defines)]),
    ...paras,
    { pPr: "", runs: mark(w, "end") },
  ];
  const plain = { like: null, likeAnchor: null, style: null } as const;
  const as = ({ pPr, runs }: NewPara) => ({ look: { pPr, run: [], words: [] }, markup: runs });
  // Word ends the text in a paragraph of its own, which a control at its end is not.
  const last = spot.where === "after" && endsContainer(n, spot.at);
  if (series === null)
    return found({
      blocks: [{ ...plain, text: "", control: { id: controlId(c), paras: all } }, ...(last ? [{ ...plain, text: "" }] : [])],
      marks,
      defines,
    });
  const offset = spot.where === "after" ? elementRange(n.t, spot.at).to : (n.t.start[spot.at] ?? 0);
  const texts = shownIn(c, n, w, offset, all);
  return found({
    blocks: all.map((p, k): NewParagraph => ({ ...plain, ...as(p), text: texts[k] ?? "", ...(k === all.length - 1 ? { alone: true as const } : {}) })),
    marks,
    defines,
  });
}

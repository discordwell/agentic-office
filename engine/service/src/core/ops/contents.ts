// update_toc resolved and written: Word's Update Table on each table of contents of the body whose entries no longer
// match the headings its switches collect (contents/). An entry that stays is changed where it stands and a new one goes
// in the style and the look of the old entry of its level, else in its level's TOC style (contents-lines.ts). Where the field's own
// paragraphs cannot stay, as when it is to show no entry, they are struck and rebuilt ones inserted after them, the
// field whole in them, begin to end. Direct mode accepts what is written tracked.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { AnchorId, ContentsHeld, OpId, PartName, UpdateToc } from "@agentic-office/types";
import { mintForOp } from "../anchors/mint.ts";
import { showsNow, wantedEntries, type Entry } from "../contents/entries.ts";
import type { OldEntry, TocField } from "../contents/fields.ts";
import type { Candidate } from "../contents/headings.ts";
import { contentsIn, heldFor } from "../contents/held.ts";
import { bookmarksByPara, contentsLinks } from "../contents/links.ts";
import { pageLabels } from "../contents/pages.ts";
import { replaceParts } from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { deletedParagraph } from "../revisions/write/runs.ts";
import { idFloor, RevisionIds } from "../revisions/write/index.ts";
import { wAt } from "../revisions/write/xml.ts";
import type { Definition } from "../styles/define.ts";
import type { StyleSheet } from "../styles/index.ts";
import { child, children, type Named, type WDoc, type WPara } from "../wml/index.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";
import { linesOf, pagedLines, type Line, type NewPara } from "./contents-lines.ts";
import { entryRuns, mark, opened, type EntryLook } from "./contents-runs.ts";
import { apart, entrySplices, markSplices, pageField, paragraphXml, type Hand, type NewMark } from "./contents-written.ts";
import { found, ownBy, refuse, type Context, type Found } from "./targets.ts";
import { firstRun, tabRunLooks } from "./usual.ts";
import { markFor, partOf, type Writer } from "./writer.ts";

export interface ContentsField {
  readonly part: PartName;
  readonly field: TocField;
  readonly update: Update;
  /** The old paragraphs' blocks, by paragraph; none where a control holds the field and `control` names it. */
  readonly blocks: ReadonlyMap<WPara, { readonly anchor: AnchorId; readonly text: string }>;
  readonly control: AnchorId | null;
  /** The text of each paragraph that stands after the update, as the view reads it. */
  readonly texts: readonly string[];
}

export interface ContentsPlan {
  readonly k: "contents";
  readonly index: number;
  readonly op: OpId;
  readonly fields: readonly ContentsField[];
  readonly notes: readonly ReceiptNote[];
  readonly defines?: readonly Definition[];
}

/** Word's words when a table of contents collects no heading, and when a list of captions collects none. */
const NONE = "No table of contents entries found.";
const NO_CAPTION = "No table of figures entries found.";

/** An element's markup. */
const source = (n: Named, el: number): string =>
  n.t.source.slice(elementRange(n.t, el).from, elementRange(n.t, el).to);

/** The children of a properties element as markup, less those named. */
function kept(n: Named, el: number, gone: readonly string[]): string {
  return el < 0
    ? ""
    : children(n, el)
        .filter((c) => !gone.includes(n.name[c] ?? ""))
        .map((c) => source(n, c))
        .join("");
}

/** The first id from `from` on that no style of the file has. */
export function freeId(sheet: StyleSheet, from: string): string {
  let id = from;
  for (let k = 1; sheet.byId.has(id); k++) id = `${from}${k}`;
  return id;
}

/** The id of the style the document names "toc <level>", or the new one a definition adds; "table of figures" of a list of captions. */
export function tocStyle(sheet: StyleSheet, f: Pick<TocField, "switches">, level: number, defines: Definition[]): string {
  const name = f.switches.captions === null ? `toc ${level}` : "table of figures";
  for (const [id, s] of sheet.byId) if (s.name?.toLowerCase() === name) return id;
  const id = freeId(sheet, f.switches.captions === null ? `TOC${level}` : "TableofFigures");
  if (!defines.some((d) => d.k === "style" && d.id === id)) {
    const normal = sheet.defaultParagraph;
    const base = normal === null ? "" : `<w:basedOn w:val="${normal}"/><w:next w:val="${normal}"/>`;
    const indent = level > 1 ? `<w:ind w:left="${(level - 1) * 220}"/>` : "";
    defines.push({
      k: "style",
      id,
      xml: `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/>${base}<w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/>${indent}</w:pPr></w:style>`,
    });
  }
  return id;
}

type W = ReturnType<typeof wAt>;

/** The look a new entry of `level` takes: the old entry's of that level, else the first old one's in its style. */
function lookOf(
  c: Context,
  n: Named,
  w: W,
  f: TocField,
  level: number,
  defines: Definition[],
): EntryLook {
  const same = f.entries.find((e) => e.level === level) ?? null;
  const any = same ?? f.entries[0] ?? null;
  const pPr = any === null ? -1 : child(n, any.para.at, "w:pPr");
  const own = pPr < 0 ? -1 : child(n, pPr, "w:pStyle");
  let props = kept(n, pPr, ["w:pStyle", "w:rPr", "w:pPrChange", "w:sectPr"]);
  if (same !== null) props = `${own < 0 ? "" : source(n, own)}${props}`;
  else
    props = `<${w.el("pStyle")} ${w.el("val")}="${tocStyle(c.wdoc.sheet, f, level, defines)}"/>${props}`;
  const run = any === null ? -1 : firstRun(n, any.para.at);
  const words = kept(n, run < 0 ? -1 : child(n, run, "w:rPr"), ["w:rPrChange"]);
  const tabs = (any === null ? [] : tabRunLooks(n, any.para.at)).map((look) =>
    look.map((x) => x.xml).join(""),
  );
  return {
    pPr: props,
    words,
    tab: tabs.length > 1 ? (tabs[0] ?? words) : words,
    page: tabs.at(-1) ?? words,
  };
}

/** What an update makes of a field's paragraphs: each of them line by line, or, `lines` null, all struck and rebuilt. */
interface Update {
  readonly lines: readonly Line[] | null;
  readonly paras: readonly NewPara[];
  readonly marks: readonly NewMark[];
}

/** The names of bookmarks to make for headings that hold none their entries can lead to, as Word names its own; it tells none apart by case. */
export class ContentsMarks {
  readonly made: Map<number, string> = new Map();
  private last: number;

  constructor(bookmarks: ReadonlyMap<number, readonly string[]>) {
    const numbers = [...bookmarks.values()].flat().map((x) => Number(/^_Toc(\d{1,15})$/iu.exec(x)?.[1] ?? 0));
    this.last = Math.max(FIRST_MARK, ...numbers);
  }

  of(heading: number): string {
    const name = this.made.get(heading) ?? `_Toc${++this.last}`;
    this.made.set(heading, name);
    return name;
  }
}

const FIRST_MARK = 200000000;

/** Whether paragraph `p`'s mark is struck. */
const struck = (n: Named, p: number): boolean =>
  child(n, child(n, child(n, p, "w:pPr"), "w:rPr"), "w:del") >= 0;

/**
 * What the field becomes, or null when it reads as its paragraphs do now; with the entries whose page numbers no layout
 * checked counted into `unchecked`.
 */
function rebuilt(
  c: Context,
  n: Named,
  f: TocField,
  held: ContentsHeld,
  bookmarks: ReadonlyMap<number, readonly string[]>,
  names: ContentsMarks,
  pages: { readonly of: (heading: Candidate) => string | null | undefined; readonly laid: boolean },
  defines: Definition[],
  unchecked: { held: number; unnumbered: number },
): Update | null {
  const want = wantedEntries(f, c.wdoc.sheet, bodyBlocks(c), pages.of, pages.laid, held);
  if (showsNow(f, want.entries)) return null;
  unchecked.held += want.held;
  unchecked.unnumbered += want.unnumbered;
  const w = wAt(n.t, f.paras[0]?.at ?? 0);
  const links = contentsLinks(n, f, bookmarks);
  const marks: NewMark[] = [];
  const to = (heading: number): string | null => {
    const own = links.to(heading);
    if (own !== null || heading < 0 || !(links.linked || links.paged)) return own;
    const name = names.of(heading);
    if (!marks.some((m) => m.para === heading)) marks.push({ para: heading, name });
    return name;
  };
  const make = (e: Entry): NewPara => {
    const look = lookOf(c, n, w, f, e.level, defines);
    return { pPr: look.pPr, runs: entryRuns(w, e, look, { ...links, to }) };
  };
  const headings = new Set(want.entries.map((e) => e.heading));
  const home = new Map([...bookmarks].flatMap(([p, own]) => own.map((name) => [name, p] as const)));
  const known = f.entries.some((e) => links.of(e.para.at).some((name) => home.has(name)));
  const leads = (old: OldEntry, e: Entry): boolean =>
    links.of(old.para.at).every((name) => {
      const at = home.get(name);
      return at === undefined ? !known : at === e.heading || !(headings.has(at) || struck(n, at));
    });
  // Not tracked, a number goes into the pending change that holds its entry, and out with it where that is rejected.
  const inField = (old: OldEntry): boolean => c.tracked !== true && pageField(n, old.para, old.page) !== null;
  const lines = apart(n, f) ? linesOf(f, want.entries, leads, make, inField) : pagedLines(f, want.entries, inField);
  if (lines !== null) return { lines, paras: [], marks };
  marks.length = 0;
  const begin = `${f.before}${opened(w, f.instr)}`;
  const none = { level: 1, words: f.switches.captions === null ? NONE : NO_CAPTION, page: "", heading: -1, block: -1 };
  const entries = want.entries.length === 0 ? [none] : want.entries;
  const out = entries.map((e, k): NewPara => {
    const made = make(e);
    return k === 0 ? { ...made, runs: `${begin}${made.runs}` } : made;
  });
  // Word ends a table of contents in a paragraph of its own where the field's end stood alone.
  const last = f.paras.at(-1);
  const alone = last !== undefined && !f.entries.some((e) => e.para === last) && f.paras.length > 1;
  const end = out.length - 1;
  if (alone)
    out.push({
      pPr: kept(n, child(n, last.at, "w:pPr"), ["w:rPr", "w:pPrChange"]),
      runs: `${mark(w, "end")}${f.after}`,
    });
  else
    out[end] = {
      pPr: out[end]?.pPr ?? "",
      runs: `${out[end]?.runs ?? ""}${mark(w, "end")}${f.after}`,
    };
  return { lines: null, paras: out, marks };
}

const bodyBlocks = (c: Context) =>
  c.bound.stories.find((s) => s.story.scope === "body")?.story.blocks ?? [];

/** The splices of a field's update in the part that holds it, `gone` writing a paragraph struck. */
function updateSplices(
  n: Named,
  f: TocField,
  u: Update,
  hand: Hand,
  gone: (para: WPara) => readonly XmlSplice[],
): XmlSplice[] {
  const last = f.paras.at(-1);
  if (last === undefined) return [];
  const w = wAt(n.t, last.at);
  const put = (after: WPara, paras: readonly NewPara[]): XmlSplice => {
    const at = elementRange(n.t, after.at).to;
    return { from: at, to: at, text: paras.map((p) => paragraphXml(w, p, hand)).join("") };
  };
  if (u.lines === null) return [...f.paras.flatMap(gone), put(last, u.paras)];
  let after = last;
  return u.lines.flatMap((line, k) => {
    if (line.k === "new") {
      // Several new ones side by side go in as one splice, in their order.
      const before = u.lines?.[k - 1];
      if (before?.k === "new") return [];
      const next = u.lines?.slice(k) ?? [];
      const until = next.findIndex((x) => x.k !== "new");
      return [put(after, (until < 0 ? next : next.slice(0, until)).filter((x) => x.k === "new"))];
    }
    after = line.para;
    return line.k === "gone" ? gone(line.para) : entrySplices(n, f, line, hand);
  });
}

/**
 * The words of the blocks that stand after the update, in order, from a draft that holds it; `blocks` has those of now,
 * none for an entry struck before.
 */
function textsOf(
  c: Context,
  part: PartName,
  n: Named,
  f: TocField,
  u: Update,
  blocks: ContentsField["blocks"],
): string[] | null {
  const first = f.paras.find((p) => blocks.has(p));
  if (first === undefined) return null;
  const hand = { ids: new RevisionIds(idFloor(c.state.doc)), stamp: c.stamp, tracked: false };
  const splices = updateSplices(n, f, u, hand, (p) => [{ ...elementRange(n.t, p.at), text: "" }]);
  splices.sort((a, b) => a.from - b.from || a.to - b.to);
  const r = replaceParts(c.state.doc, [{ part, text: spliceXml(n.t.source, splices) }]);
  if (!r.ok) return null;
  const from = bodyBlocks(c).findIndex((b) => b.source.k === "p" && b.source.para.at === first.at);
  const now = viewOf(r.doc).stories.find((s) => s.scope === "body")?.blocks ?? [];
  const stays = (l: Line): boolean => l.k === "new" || (l.k !== "gone" && blocks.has(l.para));
  const stay = u.lines === null ? u.paras.length : u.lines.filter(stays).length;
  return now.slice(from, from + stay).map((b) => (b.body.k === "text" ? b.body.text : ""));
}

export function resolveContents(
  c: Context,
  op: UpdateToc,
  index: number,
  id: OpId,
): Found<ContentsPlan> {
  const story = c.wdoc.stories.find((s) => s.scope === "body");
  const bound = c.bound.stories.find((s) => s.story.scope === "body");
  if (story === undefined || bound === undefined)
    return refuse({ code: "no_change", index, why: "same_text" });
  const n = story.named;
  const drawn = new Map((op.pages ?? []).map((p) => [p.anchor, p.page]));
  const labels = pageLabels(n, bound.story.blocks, bound.anchors, drawn);
  const numbers = new Map((op.numbers ?? []).map((x) => [`${x.anchor} ${x.held ?? ""}`, x.number]));
  const given = (h: Candidate): string | undefined => {
    const b = bound.story.blocks[h.block];
    const held = b?.body.k === "opaque" ? (b.body.held ?? []).findIndex((p) => p.para === h.para) : -1;
    return numbers.get(`${bound.anchors[h.block]} ${held < 0 ? "" : held}`);
  };
  const pages = { of: op.numbers === undefined ? (h: Candidate) => labels[h.block] : given, laid: op.pages !== undefined || op.numbers !== undefined };
  const defines: Definition[] = [];
  const fields: ContentsField[] = [];
  const unchecked = { held: 0, unnumbered: 0 };
  const all = contentsIn(story, c.wdoc.sheet, bound.story.blocks);
  const bookmarks = bookmarksByPara(n);
  const names = new ContentsMarks(bookmarks);
  for (const f of all) {
    const held = heldFor(op.held ?? [], f, all);
    if (f.unsupported !== null || held.off !== null) continue;
    const update = rebuilt(c, n, f, held, bookmarks, names, pages, defines, unchecked);
    if (update === null) continue;
    const first = f.paras[0]?.at ?? -1;
    const control = bound.story.blocks.findIndex(
      (b) =>
        b.source.k === "sdt" && b.source.sdt.at < first && first < (n.t.pair[b.source.sdt.at] ?? 0),
    );
    const own = new Set(f.paras);
    const blocks = new Map(
      bound.story.blocks.flatMap((b, k) => {
        const anchor = bound.anchors[k];
        return b.source.k !== "p" || !own.has(b.source.para) || anchor === undefined
          ? []
          : [[b.source.para, { anchor, text: b.body.k === "text" ? b.body.text : "" }] as const];
      }),
    );
    const texts = control >= 0 ? [] : textsOf(c, story.part, n, f, update, blocks);
    if (texts === null) continue;
    fields.push({
      part: story.part,
      field: f,
      update,
      blocks,
      control: control >= 0 ? (bound.anchors[control] ?? null) : null,
      texts,
    });
  }
  if (fields.length === 0) return refuse({ code: "no_change", index, why: "same_text" });
  const more = defines.length === 0 ? {} : { defines };
  const notes: ReceiptNote[] =
    unchecked.held + unchecked.unnumbered === 0 ? [] : [{ note: "pages_unchecked", ...unchecked }];
  return found({ k: "contents", index, op: id, fields, notes, ...more });
}

/** Each field's update written, tracked, the bookmarks its new links need made, and its blocks declared. */
export function writeContents(w: Writer, wdoc: WDoc, plan: ContentsPlan): void {
  for (const f of plan.fields) {
    const { n, splices } = partOf(w, wdoc, f.part);
    const hand = { ids: w.ids, stamp: w.ctx.stamp, tracked: true };
    const gone = (para: WPara): XmlSplice[] => {
      const out = deletedParagraph(n, para.at, w.ids, w.ctx.stamp);
      if (out.own && para.mark?.kind === "ins" && ownBy(w.ctx.stamp)(para.mark))
        return [{ ...elementRange(n.t, para.at), text: "" }];
      if (para.mark?.kind !== "del") markFor(w, f.part, para.at, "del", plan.op);
      return out.splices;
    };
    splices.push(...updateSplices(n, f.field, f.update, hand, gone));
    for (const m of f.update.marks) splices.push(...markSplices(n, m, w.ids));
    if (f.control !== null) {
      w.effect.changed.push({ op: plan.op, anchor: f.control, before: "", after: "" });
      continue;
    }
    declare(w, plan, f);
  }
}

/** The effect of a field's update: its blocks struck, changed and new, in the order they stand. */
function declare(w: Writer, plan: ContentsPlan, f: ContentsField): void {
  const { lines, paras } = f.update;
  const all: readonly (Line | { readonly k: "new" })[] =
    lines ?? [...f.field.paras.map((para) => ({ k: "gone" as const, para })), ...paras.map(() => ({ k: "new" as const }))];
  let prior: AnchorId | null = null;
  let made = 0;
  let at = 0;
  for (const line of all) {
    if (line.k === "new") {
      const anchor = mintForOp(w.ctx.proposal, plan.op, made++, w.issued);
      w.issued.add(anchor);
      w.effect.inserted.push({ op: plan.op, anchor, afterAnchor: prior, text: f.texts[at++] ?? "" });
      prior = anchor;
      continue;
    }
    const block = f.blocks.get(line.para);
    if (block === undefined) continue;
    const after = line.k === "gone" ? null : (f.texts[at++] ?? "");
    if (after === null) w.effect.deleted.push({ op: plan.op, anchor: block.anchor, text: block.text });
    else if (line.k !== "kept")
      w.effect.changed.push({ op: plan.op, anchor: block.anchor, before: block.text, after });
    prior = block.anchor;
  }
}

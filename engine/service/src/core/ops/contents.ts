// update_toc resolved and written: Word's Update Table on each table of contents of the body whose entries no longer
// match the headings its switches collect (contents/). Each entry goes in its level's TOC style with the look of the
// old entry of that level. Written as Word writes an update with Track Changes on: the field's paragraphs deleted and
// rebuilt ones inserted after them, the field whole in them, begin to end; direct mode accepts it.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { AnchorId, ContentsHeld, OpId, PartName, UpdateToc } from "@agentic-office/types";
import { mintForOp } from "../anchors/mint.ts";
import { showsNow, wantedEntries } from "../contents/entries.ts";
import { tocFields, type TocField } from "../contents/fields.ts";
import { heldFor } from "../contents/held.ts";
import { bookmarksByPara, contentsLinks } from "../contents/links.ts";
import { pageLabels } from "../contents/pages.ts";
import { replaceParts } from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { deletedParagraph } from "../revisions/write/runs.ts";
import { closeRevision, markRevision, newRun, openRevision, wAt } from "../revisions/write/xml.ts";
import type { Definition } from "../styles/define.ts";
import { paragraphStyleName } from "../styles/index.ts";
import { child, children, type Named, type WDoc, type WPara } from "../wml/index.ts";
import { elementRange, escapeText, spliceXml } from "../xml/index.ts";
import { entryRuns, mark, opened, type EntryLook } from "./contents-runs.ts";
import { movedTo } from "./refs.ts";
import { found, ownBy, refuse, type Context, type Found } from "./targets.ts";
import { firstRun, tabRunLooks } from "./usual.ts";
import { markFor, partOf, type Writer } from "./writer.ts";

/** A rebuilt paragraph: its properties' children and its runs, as the part writes them. */
interface NewPara {
  readonly pPr: string;
  readonly runs: string;
}

export interface ContentsField {
  readonly part: PartName;
  readonly old: readonly WPara[];
  /** The old paragraphs' blocks; empty where a control holds the field and `control` names it. */
  readonly blocks: readonly { readonly anchor: AnchorId; readonly text: string }[];
  readonly control: AnchorId | null;
  readonly paras: readonly NewPara[];
  /** Each rebuilt paragraph's text as the view reads it. */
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

/** Word's words when a table of contents collects no heading. */
const NONE = "No table of contents entries found.";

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

/** The id of the style the document names "toc <level>", or the new one a definition adds. */
function tocStyle(c: Context, level: number, defines: Definition[]): string {
  const name = `toc ${level}`;
  for (const [id, s] of c.wdoc.sheet.byId) if (s.name?.toLowerCase() === name) return id;
  const id = `TOC${level}`;
  if (!defines.some((d) => d.k === "style" && d.id === id)) {
    const normal = c.wdoc.sheet.defaultParagraph;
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
  if (same === null || own < 0)
    props = `<${w.el("pStyle")} ${w.el("val")}="${tocStyle(c, level, defines)}"/>${props}`;
  else props = `${source(n, own)}${props}`;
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

/**
 * The field's rebuilt paragraphs, the runs beside it kept where they stood, or null when they read as its paragraphs
 * do now; with the entries whose page numbers no layout checked counted into `unchecked`.
 */
function rebuilt(
  c: Context,
  n: Named,
  f: TocField,
  held: ContentsHeld,
  bookmarks: ReadonlyMap<number, readonly string[]>,
  pages: { readonly labels: readonly (string | null | undefined)[]; readonly laid: boolean },
  defines: Definition[],
  unchecked: { held: number; unnumbered: number },
): NewPara[] | null {
  const want = wantedEntries(f, c.wdoc.sheet, bodyBlocks(c), pages.labels, pages.laid, held);
  if (showsNow(f, want.entries)) return null;
  unchecked.held += want.held;
  unchecked.unnumbered += want.unnumbered;
  const w = wAt(n.t, f.paras[0]?.at ?? 0);
  const begin = `${f.before}${opened(w, f.instr)}`;
  const none = { level: 1, words: NONE, page: "", heading: -1 };
  const lines = want.entries.length === 0 ? [none] : want.entries;
  const links = contentsLinks(n, f, bookmarks);
  const out: NewPara[] = lines.map((e, k) => {
    const look = lookOf(c, n, w, f, e.level, defines);
    return { pPr: look.pPr, runs: `${k === 0 ? begin : ""}${entryRuns(w, e, look, links)}` };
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
  return out;
}

const bodyBlocks = (c: Context) =>
  c.bound.stories.find((s) => s.story.scope === "body")?.story.blocks ?? [];

const paragraph = (w: W, p: NewPara, mark: string, runs: string): string =>
  `<${w.el("p")}><${w.el("pPr")}>${p.pPr}${mark}</${w.el("pPr")}>${runs}</${w.el("p")}>`;

/** The texts the view reads for the rebuilt paragraphs, from a draft that holds them in place of the old. */
function textsOf(
  c: Context,
  part: PartName,
  n: Named,
  f: TocField,
  paras: readonly NewPara[],
): string[] | null {
  const first = f.paras[0];
  const last = f.paras.at(-1);
  if (first === undefined || last === undefined) return null;
  const w = wAt(n.t, first.at);
  const xml = paras.map((p) => paragraph(w, p, "", p.runs)).join("");
  const at = { from: elementRange(n.t, first.at).from, to: elementRange(n.t, last.at).to };
  const r = replaceParts(c.state.doc, [
    { part, text: spliceXml(n.t.source, [{ ...at, text: xml }]) },
  ]);
  if (!r.ok) return null;
  const before = c.bound.stories.find((s) => s.story.scope === "body")?.story.blocks ?? [];
  const from = before.findIndex((b) => b.source.k === "p" && b.source.para.at === first.at);
  const now = viewOf(r.doc).stories.find((s) => s.scope === "body")?.blocks ?? [];
  return now.slice(from, from + paras.length).map((b) => (b.body.k === "text" ? b.body.text : ""));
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
  const name = (p: WPara): string => paragraphStyleName(c.wdoc.sheet, p.styleId);
  const drawn = new Map((op.pages ?? []).map((p) => [p.anchor, p.page]));
  const labels = pageLabels(n, bound.story.blocks, bound.anchors, drawn);
  const pages = { labels, laid: op.pages !== undefined };
  const defines: Definition[] = [];
  const fields: ContentsField[] = [];
  const unchecked = { held: 0, unnumbered: 0 };
  const all = tocFields(n, story.blocks, name);
  const bookmarks = bookmarksByPara(n, movedTo(c.state));
  for (const f of all) {
    const held = heldFor(op.held ?? [], f, all);
    if (f.unsupported !== null || held.off !== null) continue;
    const paras = rebuilt(c, n, f, held, bookmarks, pages, defines, unchecked);
    if (paras === null) continue;
    const blocks = f.paras.flatMap((p) => {
      const k = bound.story.blocks.findIndex((b) => b.source.k === "p" && b.source.para === p);
      const b = bound.story.blocks[k];
      const anchor = bound.anchors[k];
      return b === undefined || anchor === undefined
        ? []
        : [{ anchor, text: b.body.k === "text" ? b.body.text : "" }];
    });
    const first = f.paras[0]?.at ?? -1;
    const control = bound.story.blocks.findIndex(
      (b) =>
        b.source.k === "sdt" && b.source.sdt.at < first && first < (n.t.pair[b.source.sdt.at] ?? 0),
    );
    const texts = control >= 0 ? [] : textsOf(c, story.part, n, f, paras);
    if (texts === null) continue;
    fields.push({
      part: story.part,
      old: f.paras,
      blocks: control >= 0 ? [] : blocks,
      control: control >= 0 ? (bound.anchors[control] ?? null) : null,
      paras,
      texts,
    });
  }
  if (fields.length === 0) return refuse({ code: "no_change", index, why: "same_text" });
  const more = defines.length === 0 ? {} : { defines };
  const notes: ReceiptNote[] =
    unchecked.held + unchecked.unnumbered === 0 ? [] : [{ note: "pages_unchecked", ...unchecked }];
  return found({ k: "contents", index, op: id, fields, notes, ...more });
}

/** The old paragraphs deleted and the rebuilt ones inserted after them, tracked; their blocks declared. */
export function writeContents(w: Writer, wdoc: WDoc, plan: ContentsPlan): void {
  for (const f of plan.fields) {
    const part = partOf(w, wdoc, f.part);
    const n = part.n;
    const last = f.old.at(-1);
    if (last === undefined) continue;
    for (const para of f.old) {
      const gone = deletedParagraph(n, para.at, w.ids, w.ctx.stamp);
      if (gone.own && para.mark?.kind === "ins" && ownBy(w.ctx.stamp)(para.mark))
        part.splices.push({ ...elementRange(n.t, para.at), text: "" });
      else {
        part.splices.push(...gone.splices);
        if (para.mark?.kind !== "del") markFor(w, f.part, para.at, "del", plan.op);
      }
    }
    const x = wAt(n.t, last.at);
    const xml = f.paras
      .map((p) => {
        const mark = `<${x.el("rPr")}>${markRevision(x, "ins", w.ids, w.ctx.stamp)}</${x.el("rPr")}>`;
        return paragraph(
          x,
          p,
          mark,
          `${openRevision(x, "ins", w.ids, w.ctx.stamp)}${p.runs}${closeRevision(x, "ins")}`,
        );
      })
      .join("");
    const at = elementRange(n.t, last.at).to;
    part.splices.push({ from: at, to: at, text: xml });
    if (f.control !== null) {
      w.effect.changed.push({ op: plan.op, anchor: f.control, before: "", after: "" });
      continue;
    }
    for (const b of f.blocks)
      w.effect.deleted.push({ op: plan.op, anchor: b.anchor, text: b.text });
    let prior = f.blocks.at(-1)?.anchor ?? null;
    f.texts.forEach((text, k) => {
      const anchor = mintForOp(w.ctx.proposal, plan.op, k, w.issued);
      w.issued.add(anchor);
      w.effect.inserted.push({ op: plan.op, anchor, afterAnchor: prior, text });
      prior = anchor;
    });
  }
}

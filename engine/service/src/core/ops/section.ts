// set_section: a section's page setup, Word's Layout > Page Setup, written in its w:sectPr and tracked as Word tracks
// a section's change (w:sectPrChange, ECMA-376 17.13.5.32). Linking its headers and footers to the section before
// takes out its own references, which no tracked change can record, so that alone is not tracked; a part no section
// names any more leaves the view, its blocks deleted. Taking them as its own copies them (section-own.ts), each copy's
// reference in place of one that names the part the section before shows; a kind it shows none of, or `make` asks,
// is a new part (section-made.ts). Where the section shows them through breaks that are pending insertions, the copy
// goes to the break that names them and their reference to the section (handedBy), so Reject leaves it what it named.
import type { OpEffect, ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type {
  AnchorId,
  InsertBlocks,
  NewStory,
  OpId,
  PartName,
  SetSection,
} from "@agentic-office/types";
import { ownStamp } from "@agentic-office/types";
import type { ViewBlock } from "../projection/model.ts";
import { endsContainer } from "../revisions/write/blocks.ts";
import { recordedProperties, savedProperties } from "../revisions/write/props.ts";
import { wAt } from "../revisions/write/xml.ts";
import { relationshipsOf } from "../opc/index.ts";
import {
  attr,
  child,
  children,
  followingReferences,
  referencesOf,
  sectionProps,
  setupOf,
  type Named,
  type WDoc,
} from "../wml/index.ts";
import { elementRange, tokenText, type XmlSplice } from "../xml/index.ts";
import type { Definition } from "../styles/define.ts";
import { madeStories, writeMade, type MadeStory } from "./section-made.ts";
import { pageOf, roomProblem, setupChildren, withNumbering } from "./section-markup.ts";
import { kindsOf, ownCopies, writeCopies, type HdrFtr, type OwnCopy } from "./section-own.ts";
import { found, locateTarget, refuse, type Context, type Found, type Target } from "./targets.ts";
import { partOf, type Writer } from "./writer.ts";

export interface SectionPlan {
  readonly k: "section";
  readonly index: number;
  readonly op: OpId;
  readonly anchor: AnchorId;
  readonly part: PartName;
  /** The w:sectPr. */
  readonly sect: number;
  /** Its new setup children, or null when the setup stays. */
  readonly props: string | null;
  /**
   * A tracked save's change of its page numbering, which Word shows and rejects no change of, so it is written
   * directly (numbersDirect): `alone` where its setup changes in nothing else. Null where the save tracks none.
   */
  readonly numbers: { readonly alone: boolean } | null;
  /** The references a link to the section before takes out. */
  readonly unlink: readonly number[];
  /** The headers and footers it takes as its own. */
  readonly copies: readonly OwnCopy[];
  /** By copy: the pending break whose reference the section takes, the copy going to the break; null for none. */
  readonly handed: readonly (Handed | null)[];
  /** The headers and footers it is given new (section-made.ts), and the styles they add. */
  readonly made: readonly MadeStory[];
  readonly defines: readonly Definition[];
  /** Its references that follow the section before's (wml/sections.ts) and that a copy's reference replaces. */
  readonly replaced: readonly number[];
  /** The blocks of each part the link leaves no section naming. */
  readonly gone: OpEffect["deleted"];
  /** The section mark of the break that ends the section; null for the body's last section. */
  readonly mark: AnchorId | null;
  readonly notes: readonly ReceiptNote[];
  /** Its text's width in twips before and after, when the change moves it in a section of one column. */
  readonly text: { readonly was: number; readonly now: number } | null;
  /** The tables of the section that keep their widths all the same (SetSection.keepWidths). */
  readonly keepWidths: readonly AnchorId[];
}

const REFERENCE: Readonly<Record<string, HdrFtr>> = {
  "w:headerReference": "hdr",
  "w:footerReference": "ftr",
};

/** A reference a pending break holds, which a section after it takes in place of its copy. */
interface Handed {
  /** The break's w:sectPr. */
  readonly holder: number;
  /** The reference in it. */
  readonly ref: number;
  /** The break's section mark. */
  readonly mark: AnchorId | null;
}

/** Whether section properties end a paragraph whose mark is a pending insertion: rejecting it takes them away. */
function endsInserted(n: Named, sect: number): boolean {
  const pPr = n.t.parent[sect] ?? -1;
  const rPr = n.name[pPr] === "w:pPr" ? child(n, pPr, "w:rPr") : -1;
  return rPr >= 0 && child(n, rPr, "w:ins") >= 0;
}

/**
 * The reference a copy for section `sect` changes places with: the one of its kind the section shows through breaks
 * that are all pending insertions. Word tracks no reference, and a rejected break hands its own on only to a section
 * that has none of the kind (carry.ts), so a copy written in `sect` would stay after Reject and the reference it named
 * before the breaks would be gone. With the copy in the break and the reference in `sect`, Reject takes the copy away
 * with the break. Null where a break that stays is between them, or the reference follows the section before's.
 */
function handedBy(
  c: Context,
  n: Named,
  follows: ReadonlySet<number>,
  sect: number,
  copy: OwnCopy,
): Handed | null {
  const all = sectionProps(n);
  for (let k = all.indexOf(sect) - 1; k >= 0; k--) {
    const holder = all[k] ?? -1;
    if (!endsInserted(n, holder)) return null;
    const ref = referencesOf(n, holder).find(
      (r) =>
        REFERENCE[n.name[r] ?? ""] === copy.which &&
        (attr(n, r, "w", "type") ?? "default") === copy.kind,
    );
    if (ref !== undefined)
      return follows.has(ref) ? null : { holder, ref, mark: markOf(c, holder) };
  }
  return null;
}

/** A refusal of op `index` in its own words: a section has no refusal code of its own. */
export const sectionRefusal = (
  index: number,
  problem: string,
  expected: string,
): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}]`, problem, expected, didYouMean: null }],
});

/** The token a block's source starts at. */
export function sourceAt(b: ViewBlock): number {
  const s = b.source;
  if (s.k === "tbl") return s.table.at;
  if (s.k === "row") return s.cell?.at ?? s.row.at;
  if (s.k === "sdt") return s.sdt.at;
  return s.para.at;
}

/** The body's child element that holds token `at`, or -1 when no w:body holds it. */
export function bodyChild(n: Named, at: number): number {
  let x = at;
  while (x >= 0 && n.name[n.t.parent[x] ?? -1] !== "w:body") x = n.t.parent[x] ?? -1;
  return x;
}

/**
 * The section properties that end the section body child `x` is in, or that follows it (`after`): a paragraph's own
 * w:sectPr from `x` on, else the body's; -1 for none.
 */
export function sectionFrom(n: Named, x: number, after = false): number {
  for (const s of children(n, n.t.parent[x] ?? -1)) {
    if (s < x || (after && s === x)) continue;
    if (n.name[s] === "w:sectPr") return s;
    const pPr = n.name[s] === "w:p" ? child(n, s, "w:pPr") : -1;
    const sect = pPr < 0 ? -1 : child(n, pPr, "w:sectPr");
    if (sect >= 0) return sect;
  }
  return -1;
}

/**
 * The section a batch's new section break goes into (section-breaks.ts): its properties and its mark. Refused inside a
 * table, a control, a header or a note, with words, and at the body's end, where it would leave an empty last section
 * that Word prints as a blank page; a later insert of the batch after the same block goes after the break, so the
 * break is not at the end.
 */
export function breaksAt(
  c: Context,
  op: InsertBlocks,
  index: number,
  t: Target,
  element: number,
): Found<{ readonly sect: number; readonly mark: AnchorId | null }> {
  const no = (problem: string): Found<{ sect: number; mark: AnchorId | null }> =>
    refuse(
      sectionRefusal(
        index,
        problem,
        "a section break between two paragraphs or tables of the body",
      ),
    );
  const story = c.wdoc.stories.find((s) => s.scope === "body");
  if (story === undefined || t.block.scope !== "body")
    return no("a section break goes only in the body");
  const n = story.named;
  if (n.name[n.t.parent[element] ?? -1] !== "w:body")
    return no(`{${t.anchor}} is inside a table or a control, where no section can end`);
  const worded = (b: InsertBlocks["blocks"][number]): boolean =>
    (b.text ?? "") !== "" || b.links !== undefined;
  if (op.blocks.some((b) => b.section !== undefined && worded(b)))
    return no("a section break holds no words");
  const sect = sectionFrom(n, element, op.where === "after");
  if (sect < 0) return no(`no section of the body follows {${t.anchor}}`);
  const last = op.blocks.at(-1);
  const stacked = (c.batch ?? []).some(
    (o, k) =>
      k > index && o.op === "insert_blocks" && o.where === "after" && o.anchor === op.anchor,
  );
  const ends = op.where === "after" && last?.section !== undefined && endsContainer(n, element);
  if (ends && !stacked)
    return no("a section break at the end of the document leaves an empty last section");
  return found({ sect, mark: markOf(c, sect) });
}

/** The anchor of the section mark that shows `sect`, or null for the body's own section properties. */
function markOf(c: Context, sect: number): AnchorId | null {
  for (const s of c.bound.stories)
    for (const [i, b] of s.story.blocks.entries())
      if (b.source.k === "sect" && b.source.para.sect === sect) return s.anchors[i] ?? null;
  return null;
}

/** Another author's pending change of the section's properties, which a write may not record over. */
function foreignChange(c: Context, n: Named, sect: number): boolean {
  const change = child(n, sect, "w:sectPrChange");
  return (
    change >= 0 && !ownStamp(c.stamp, attr(n, change, "w", "author"), attr(n, change, "w", "date"))
  );
}

/** The body's story and the section properties of the section that holds the target, or null. */
function sectionOf(
  c: Context,
  b: ViewBlock,
): { readonly n: Named; readonly part: PartName; readonly sect: number } | null {
  const story = c.wdoc.stories.find((s) => s.scope === "body");
  if (story === undefined || b.scope !== "body") return null;
  const x = bodyChild(story.named, sourceAt(b));
  const sect = x < 0 ? -1 : sectionFrom(story.named, x);
  return sect < 0 ? null : { n: story.named, part: story.part, sect };
}

/** Why a section cannot take this change, as a problem and what to send instead; null when it can. */
function setupProblem(
  c: Context,
  at: { readonly n: Named; readonly sect: number },
  room: string | null,
  unlink: readonly number[],
  tracked: boolean,
): readonly [string, string] | null {
  if (foreignChange(c, at.n, at.sect))
    return [
      "another author's pending change of this section's page setup stands",
      "that change accepted or rejected first",
    ];
  if (room !== null) return [`the page would leave no room for text: ${room}`, "smaller margins"];
  if (unlink.length === 0) return null;
  if (sectionProps(at.n)[0] === at.sect)
    return ["the first section has no section before it to follow", "its own header and footer"];
  return tracked
    ? [
        "Word tracks no change of a section's headers and footers, so linking them cannot be tracked",
        "the headers and footers as they are, or a save without tracking",
      ]
    : null;
}

export function resolveSection(
  c: Context,
  op: SetSection,
  index: number,
  id: OpId,
  tracked: boolean,
): Found<SectionPlan> {
  const t = locateTarget(c, op.anchor);
  if (!t.ok) return t;
  const at = sectionOf(c, t.value.block);
  if (at === null)
    return refuse(
      sectionRefusal(index, `{${op.anchor}} is in no section of the body`, "a block of the body"),
    );
  const was = setupOf(at.n, at.sect);
  const page = pageOf(was, op);
  const linked = kindsOf(op.linked);
  const own = kindsOf(op.own);
  const follows = followingReferences(at.n, relationshipsOf(c.state.doc, at.part));
  const unlink = referencesOf(at.n, at.sect).filter((r) => {
    const kind = REFERENCE[at.n.name[r] ?? ""];
    return kind !== undefined && linked.has(kind) && !follows.has(r);
  });
  const section = sectionProps(at.n).indexOf(at.sect) + 1;
  const owned = ownCopies(c, section, own);
  const defines: Definition[] = [];
  const fresh = ("none" in owned ? owned.none : []).map((which): NewStory => ({
    which: which === "hdr" ? "header" : "footer",
    pages: "every",
  }));
  const make = [...(op.make ?? []), ...fresh];
  const given = madeStories(c, at, section, { ...op, make }, defines);
  const problem: readonly [string, string] | null = [...linked].some((k) => own.has(k))
    ? ["a section's header or footer is either its own or the section before's", "linked or own"]
    : "problem" in owned
      ? owned.problem
      : "problem" in given
        ? given.problem
        : setupProblem(c, at, roomProblem(page), unlink, tracked);
  if (problem !== null) return refuse(sectionRefusal(index, ...problem));
  const copies = "copies" in owned ? owned.copies : [];
  const { stories: made, firstPage } =
    "stories" in given ? given : { stories: [], firstPage: null };
  const replaced = referencesOf(at.n, at.sect).filter((r) =>
    [...copies, ...made].some(
      (x) =>
        follows.has(r) &&
        REFERENCE[at.n.name[r] ?? ""] === x.which &&
        (attr(at.n, r, "w", "type") ?? "default") === x.kind,
    ),
  );
  const renumbered = page.numbersFrom !== was.numbersFrom;
  const alone =
    firstPage === null &&
    page.width === was.width &&
    page.height === was.height &&
    page.columns === was.columns &&
    JSON.stringify(page.margins) === JSON.stringify(was.margins);
  const same = alone && !renumbered;
  if (same && unlink.length === 0 && copies.length === 0 && made.length === 0)
    return refuse({ code: "no_change", index, why: "already_formatted" });
  const across = (p: {
    readonly width: number;
    readonly margins: { left: number; right: number };
  }) => p.width - p.margins.left - p.margins.right;
  const text = { was: across(was), now: across(page) };
  return found({
    k: "section",
    index,
    op: id,
    anchor: op.anchor,
    part: at.part,
    sect: at.sect,
    props: same
      ? null
      : setupChildren(at.n, at.sect, page, was.start, wAt(at.n.t, at.sect), false, firstPage),
    numbers: tracked && renumbered ? { alone } : null,
    unlink,
    copies,
    handed: copies.map((copy) => handedBy(c, at.n, follows, at.sect, copy)),
    made,
    defines,
    replaced,
    gone: goneWith(c, at, unlink, id),
    mark: markOf(c, at.sect),
    notes:
      tracked && renumbered
        ? [{ note: "numbering_direct", was: was.numbersFrom, now: page.numbersFrom }]
        : [],
    text: was.columns === 1 && page.columns === 1 && text.was !== text.now ? text : null,
    keepWidths: op.keepWidths ?? [],
  });
}

/** The blocks of each part only the references `drop` name, which leaves the view once they go. */
function goneWith(
  c: Context,
  at: { readonly n: Named; readonly part: PartName },
  drop: readonly number[],
  op: OpId,
): OpEffect["deleted"] {
  if (drop.length === 0) return [];
  const byId = new Map(relationshipsOf(c.state.doc, at.part).map((r) => [r.id, r.part]));
  const partOfRef = (r: number): PartName | null =>
    byId.get(attr(at.n, r, "r", "id") ?? "") ?? null;
  const kept = new Set<PartName | null>();
  for (const s of sectionProps(at.n))
    for (const r of referencesOf(at.n, s)) if (!drop.includes(r)) kept.add(partOfRef(r));
  const gone = new Set(drop.map(partOfRef).filter((p) => p !== null && !kept.has(p)));
  return c.bound.stories.flatMap((s) =>
    s.story.blocks.flatMap((b, i) => {
      const anchor = s.anchors[i];
      if (!gone.has(s.story.part) || anchor === undefined) return [];
      return [{ op, anchor, text: b.body.k === "text" ? b.body.text : "" }];
    }),
  );
}

const sourceOf = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/**
 * Section properties as a tracked write gives them (`text`, the setup children `props` and the change that records
 * the earlier ones), their page numbering written directly: Word lists no change for section properties that differ
 * in page numbering alone, and rejecting all changes leaves it. So the earlier properties recorded take the numbering
 * as written, and a change that then records no other difference (`alone`, where no earlier change of the author's
 * was pending) is not written.
 */
function numbersDirect(n: Named, sect: number, text: string, props: string, alone: boolean): string {
  const el = wAt(n.t, sect);
  const close = `</${el.el("sectPrChange")}>`;
  const from = text.lastIndexOf(`<${el.el("sectPrChange")}`);
  const to = from < 0 ? -1 : text.indexOf(close, from);
  if (from < 0 || to < 0) return text;
  const without = `${text.slice(0, from)}${text.slice(to + close.length)}`;
  if (alone && child(n, sect, "w:sectPrChange") < 0) return without;
  const inner = `<${el.el("sectPr")}>`;
  const at = text.indexOf(inner, from);
  const end = text.lastIndexOf(`</${el.el("sectPr")}>`, to);
  if (at < 0 || at > to || end < at) return text;
  const recorded = withNumbering(text.slice(at + inner.length, end), props, el);
  return recorded === recordedProperties(el, "w:sectPr", props)
    ? without
    : `${text.slice(0, at + inner.length)}${recorded}${text.slice(end)}`;
}

/**
 * Section properties `sect` with these setup children (null: as they are), tracked as a section change (a direct
 * save's under a pending one of the author's own, savedProperties) but for the page numbering `numbers` names
 * (numbersDirect), the references `drop` names taken out, and `refs`, new references, put first, where the schema has
 * them.
 */
export function sectionSplice(
  w: Writer,
  n: Named,
  sect: number,
  props: string | null,
  drop: readonly number[],
  refs = "",
  numbers: SectionPlan["numbers"] = null,
): XmlSplice {
  let splice: XmlSplice = { ...elementRange(n.t, sect), text: sourceOf(n, sect) };
  if (props !== null) {
    const r = savedProperties(w.ctx.mode === "direct", n, sect, "w:sectPr", props, w.ids, w.ctx.stamp);
    if (!r.ok) throw new RangeError(`section properties: ${r.why}`);
    splice =
      numbers === null
        ? r.splice
        : { ...r.splice, text: numbersDirect(n, sect, r.splice.text, props, numbers.alone) };
  }
  let text = splice.text;
  for (const ref of drop) text = text.replace(sourceOf(n, ref), "");
  if (refs === "") return { ...splice, text };
  const end = startTagEnd(text);
  const open = text.slice(0, end);
  const name = /^<([^\s/>]+)/u.exec(tokenText(n.t, sect))?.[1] ?? "";
  text = open.endsWith("/>")
    ? `${open.slice(0, -2).trimEnd()}>${refs}</${name}>${text.slice(end)}`
    : `${open}${refs}${text.slice(end)}`;
  return { ...splice, text };
}

/** Where the start tag that opens `text` ends: past its ">", outside quoted values. */
function startTagEnd(text: string): number {
  let quote = "";
  for (let i = 1; i < text.length; i++) {
    const ch = text.charAt(i);
    if (quote !== "") quote = ch === quote ? "" : quote;
    else if (ch === '"' || ch === "'") quote = ch;
    else if (ch === ">") return i + 1;
  }
  throw new RangeError("section properties: no start tag");
}

export function writeSection(w: Writer, wdoc: WDoc, plan: SectionPlan): void {
  const part = partOf(w, wdoc, plan.part);
  const at = { n: part.n, sect: plan.sect, part: plan.part };
  const copied = plan.copies.length === 0 ? [] : writeCopies(w, wdoc, plan.op, plan.copies, at);
  const minted = plan.copies.reduce((k, x) => k + x.from.length, 0);
  // A copy's reference, or the pending break's own in its place, the copy's then going to the break.
  const breaks = new Map<number, { drop: number[]; refs: string; mark: AnchorId | null }>();
  const own = copied.map((copy, k) => {
    const h = plan.handed[k] ?? null;
    if (h === null) return copy;
    const b = breaks.get(h.holder) ?? { drop: [], refs: "", mark: h.mark };
    breaks.set(h.holder, { ...b, drop: [...b.drop, h.ref], refs: `${b.refs}${copy}` });
    return sourceOf(part.n, h.ref);
  });
  const refs = `${own.join("")}${writeMade(w, plan.op, plan.made, at, minted)}`;
  const drop = [...plan.unlink, ...plan.replaced];
  part.splices.push(sectionSplice(w, part.n, plan.sect, plan.props, drop, refs, plan.numbers));
  for (const [holder, b] of breaks) {
    part.splices.push(sectionSplice(w, part.n, holder, null, b.drop, b.refs));
    if (b.mark !== null)
      w.effect.changed.push({ op: plan.op, anchor: b.mark, before: "", after: "" });
  }
  w.effect.deleted.push(...plan.gone);
  if (plan.mark !== null)
    w.effect.changed.push({ op: plan.op, anchor: plan.mark, before: "", after: "" });
}

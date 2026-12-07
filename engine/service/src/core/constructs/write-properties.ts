// A PropertiesPlan written: each property's element given its new text, or added last in its part's root. Direct in
// either mode, as Word tracks no property. A part is written once per batch, with the property a bound control's
// fill writes (write-fill.ts): of two writes of one element, the later wins. A part the file lacks is made as Word
// writes it, with the package's relationship to it and its content type. The languages' styles part is written with
// the batch's definitions (styles/define.ts); their runs here.
import type { AnchorId, PartName } from "@agentic-office/types";
import { bindAnchors, type BoundDoc } from "../anchors/bind.ts";
import {
  NEW_PROPERTY_PART,
  partXml,
  propertySplice,
  PROPERTY_AT,
  XML_DECLARATION,
} from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { nextRunProps } from "../revisions/write/format.ts";
import { changeProperties } from "../revisions/write/props.ts";
import type { Relanguage } from "../styles/define.ts";
import { carried, langSplices, type LanguageSlot } from "../styles/language.ts";
import { child, type Named } from "../wml/names.ts";
import {
  elementRange,
  spliceXml,
  tokenizeXml,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import type { ConstructState } from "./host.ts";
import type { PropertiesPlan } from "./properties.ts";

/** The part's tokens, or a new part's as Word writes it empty; null for a part that does not read. */
function tokensOf(s: ConstructState, part: PartName): XmlTokens | null {
  const read = partXml(s.host.state.doc, part);
  if (read !== undefined) return read.ok ? read.xml.tokens : null;
  const made = NEW_PROPERTY_PART[part];
  const fresh = made === undefined ? null : tokenizeXml(`${XML_DECLARATION}${made.text}`);
  return fresh?.ok === true ? fresh.tokens : null;
}

/** The w:lang element `lang` as it reads with these slots. */
function relabelled(n: Named, lang: number, set: ReadonlyMap<LanguageSlot, string>): string {
  const range = elementRange(n.t, lang);
  const src = n.t.source.slice(range.from, range.to);
  const splices = langSplices(n, lang, set).map((sp) => ({
    ...sp,
    from: sp.from - range.from,
    to: sp.to - range.from,
  }));
  return spliceXml(src, splices);
}

/** The w:p that holds element `el`, or -1. */
function paragraphOf(n: Named, el: number): number {
  let p = n.t.parent[el] ?? -1;
  while (p >= 0 && n.name[p] !== "w:p") p = n.t.parent[p] ?? -1;
  return p;
}

/** A block whose runs a change of language rewrites: a text block, or a block content control, which shows whole. */
interface Rewritten {
  readonly anchor: AnchorId;
  readonly text: string;
  readonly control: boolean;
}

/** Each paragraph of the story whose runs the change rewrites, by its token, with the block it shows in. */
function blocksOf(story: BoundDoc["stories"][number]): Map<number, Rewritten> {
  const out = new Map<number, Rewritten>();
  story.story.blocks.forEach((b, i) => {
    const anchor = story.anchors[i];
    if (anchor === undefined) return;
    if (b.source.k === "p" && b.body.k === "text")
      out.set(b.source.para.at, { anchor, text: b.body.text, control: false });
    else if (b.body.k === "opaque")
      for (const h of b.body.held ?? []) out.set(h.para.at, { anchor, text: "", control: true });
  });
  return out;
}

/**
 * Each run of a text block or a block content control that carried an old language in a slot takes the new one, as
 * a format change of its properties, so tracked mode records it as Word does; each such block is declared formatted,
 * a control changed. Comments keep theirs, as does a run under another author's pending change.
 */
function relanguageRuns(s: ConstructState, plan: PropertiesPlan, change: Relanguage): void {
  if (change.changes.every((c) => c.from === "")) return;
  const host = s.host;
  const bound = bindAnchors(viewOf(host.state.doc), host.state.anchors);
  for (const story of bound.stories) {
    if (story.story.scope === "cmt" || story.story.lock !== null) continue;
    const blocks = blocksOf(story);
    const touched = new Map<AnchorId, Rewritten>();
    const n = host.wdoc.stories.find((x) => x.part === story.story.part)?.named;
    if (n === undefined) continue;
    const splices: XmlSplice[] = [];
    for (let el = 0; el < n.t.count; el++) {
      if (n.name[el] !== "w:r" || n.t.kind[el] !== TOKEN.start) continue;
      const rPr = child(n, el, "w:rPr");
      const lang = rPr < 0 ? -1 : child(n, rPr, "w:lang");
      const b = blocks.get(paragraphOf(n, el));
      const set = lang < 0 ? new Map() : carried(n, lang, change.changes);
      if (set.size === 0 || b === undefined) continue;
      const next = nextRunProps(n, el, {}).replace(
        n.t.source.slice(elementRange(n.t, lang).from, elementRange(n.t, lang).to),
        relabelled(n, lang, set),
      );
      const written = changeProperties(n, el, "w:rPr", next, host.ids, host.ctx.stamp);
      if (!written.ok) continue;
      splices.push(written.splice);
      touched.set(b.anchor, b);
    }
    if (splices.length > 0) host.part(story.story.part).splices.push(...splices);
    for (const b of touched.values())
      if (b.control)
        host.effect.changed.push({ op: plan.op, anchor: b.anchor, before: "", after: "" });
      else host.effect.formatted.push({ op: plan.op, anchor: b.anchor, what: "run", text: b.text });
  }
}

export function writeProperties(s: ConstructState, plan: PropertiesPlan): void {
  for (const change of plan.defines ?? []) {
    relanguageRuns(s, plan, change);
    s.declare({
      op: plan.op,
      kind: "property",
      on: null,
      key: "language",
      before: change.changes.map((c) => c.from).join(", "),
      after: change.changes.map((c) => c.to).join(", "),
    });
  }
  for (const p of plan.set) {
    const part = PROPERTY_AT[p.name].part;
    const tokens = tokensOf(s, part);
    if (tokens === null) continue;
    s.propertyEdit(part, propertySplice(tokens, p.name, p.after));
    s.declare({
      op: plan.op,
      kind: "property",
      on: null,
      key: p.name,
      before: p.before,
      after: p.after,
    });
  }
}

/** Each property part the batch edits, written once; a new one registered with the package. */
export function finishProperties(s: ConstructState): void {
  for (const [part, splices] of s.properties) {
    const tokens = tokensOf(s, part);
    if (tokens === null) continue;
    const merged: XmlSplice[] = [];
    for (const x of splices) {
      const k = merged.findIndex((m) => m.from === x.from && m.to === x.to && m.from < m.to);
      if (k < 0) merged.push(x);
      else merged[k] = x;
    }
    s.fresh.push({ part, text: spliceXml(tokens.source, merged) });
    const made = NEW_PROPERTY_PART[part];
    if (made !== undefined && partXml(s.host.state.doc, part) === undefined)
      s.registry.push({ source: null, fresh: [{ name: part, rel: made.rel, type: made.type }] });
  }
}

// A PropertiesPlan written: each property's element given its new text, or added last in its part's root. Direct in
// either mode, as Word tracks no property. A part is written once per batch, with the property a bound control's
// fill writes (write-fill.ts): of two writes of one element, the later wins. A part the file lacks is made as Word
// writes it, with the package's relationship to it and its content type. The languages' styles part is written with
// the batch's definitions (styles/define.ts); their runs here.
import type { AnchorId, PartName } from "@agentic-office/types";
import { bindAnchors } from "../anchors/bind.ts";
import {
  emptyPropertyPart,
  NEW_PROPERTY_PART,
  partXml,
  propertyPart,
  propertySplice,
} from "../opc/index.ts";
import { shownText } from "../projection/box-words.ts";
import { viewOf } from "../projection/view.ts";
import { nextRunProps } from "../revisions/write/format.ts";
import { changeProperties, current } from "../revisions/write/props.ts";
import type { Relanguage } from "../styles/define.ts";
import { carried, droppedSlots, relabelled } from "../styles/language.ts";
import {
  elementRange,
  spliceXml,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import type { ConstructState } from "./host.ts";
import { langMarks, langRuns } from "./marked.ts";
import type { PropertiesPlan } from "./properties.ts";

/** The part's tokens, or a new part's as Word writes it empty; null for a part that does not read. */
function tokensOf(s: ConstructState, part: PartName): XmlTokens | null {
  const read = partXml(s.host.state.doc, part);
  if (read !== undefined) return read.ok ? read.xml.tokens : null;
  return emptyPropertyPart(part);
}

/**
 * Each run of a text block, a block content control, or a box or a picture alone in its paragraph, that carried an old
 * language in a slot takes the new one, and each that holds a language the change takes off runs loses it, as a format
 * change of its properties, so tracked mode records it as Word does; so does each paragraph mark that carried an old
 * language (its w:pPr/w:rPr). Each such block is declared formatted, one that is no text block changed. Comments keep
 * theirs, as does a run or a mark under another author's pending change (langRuns, langMarks).
 */
function relanguageRuns(s: ConstructState, plan: PropertiesPlan, change: Relanguage): void {
  if (change.changes.every((c) => c.from === "") && change.unmark === undefined) return;
  const host = s.host;
  const bound = bindAnchors(viewOf(host.state.doc), host.state.anchors);
  const touched = new Map<AnchorId, { readonly text: string; readonly format: boolean }>();
  const runs = langRuns(bound.view).map((r) => ({ ...r, mark: false }));
  const marks = langMarks(bound.view).map((r) => ({ ...r, mark: true }));
  for (const r of [...runs, ...marks]) {
    const set = carried(r.n, r.lang, change.changes);
    const drop = r.mark
      ? new Set<never>()
      : droppedSlots(r.n, r.lang, change.unmark, change.unmark?.runs);
    const story = bound.stories[r.story];
    const block = story?.story.blocks[r.block];
    const anchor = story?.anchors[r.block];
    if (set.size + drop.size === 0 || story === undefined || block === undefined) continue;
    if (anchor === undefined) continue;
    const range = elementRange(r.n.t, r.lang);
    const props = r.n.t.parent[r.lang] ?? -1;
    const now = r.mark ? current(r.n, props) : nextRunProps(r.n, r.run, {});
    const lang = r.n.t.source.slice(range.from, range.to);
    const next = now.replace(lang, relabelled(r.n, r.lang, set, drop));
    const at = r.mark ? props : r.run;
    const written = changeProperties(r.n, at, "w:rPr", next, host.ids, host.ctx.stamp);
    if (!written.ok) continue;
    host.part(story.story.part).splices.push(written.splice);
    touched.set(anchor, { text: shownText(block.body), format: block.body.k === "text" });
  }
  for (const [anchor, b] of touched)
    if (b.format) host.effect.formatted.push({ op: plan.op, anchor, what: "run", text: b.text });
    else host.effect.changed.push({ op: plan.op, anchor, before: b.text, after: b.text });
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
    const part = propertyPart(s.host.state.doc, p.name);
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

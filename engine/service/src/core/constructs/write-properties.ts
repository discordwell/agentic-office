// A PropertiesPlan written: each property's element given its new text, or added last in its part's root. Direct in
// either mode, as Word tracks no property. A part is written once per batch, with the property a bound control's
// fill writes (write-fill.ts): of two writes of one element, the later wins. A part the file lacks is made as Word
// writes it, with the package's relationship to it and its content type. The language's styles part is written with
// the batch's definitions (styles/define.ts); its runs here.
import type { AnchorId, PartName } from "@agentic-office/types";
import { bindAnchors } from "../anchors/bind.ts";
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
import { langValSplice } from "../styles/language.ts";
import { attr, child, type Named } from "../wml/names.ts";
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

/** The w:lang element `lang` as it reads with w:val `to`. */
function relabelled(n: Named, lang: number, to: string): string {
  const range = elementRange(n.t, lang);
  const sp = langValSplice(n, lang, to);
  const src = n.t.source.slice(range.from, range.to);
  return `${src.slice(0, sp.from - range.from)}${sp.text}${src.slice(sp.to - range.from)}`;
}

/** The w:p that holds element `el`, or -1. */
function paragraphOf(n: Named, el: number): number {
  let p = n.t.parent[el] ?? -1;
  while (p >= 0 && n.name[p] !== "w:p") p = n.t.parent[p] ?? -1;
  return p;
}

/**
 * Each run of a text block that carried the old language takes the new one, as a format change of its properties, so
 * tracked mode records it as Word does; each such block is declared formatted. Comments keep theirs, as do runs of a
 * block shown whole as an object (a table of contents in a control) and a run under another author's pending change.
 */
function relanguageRuns(s: ConstructState, plan: PropertiesPlan, change: Relanguage): void {
  if (change.from === "") return;
  const host = s.host;
  const bound = bindAnchors(viewOf(host.state.doc), host.state.anchors);
  for (const story of bound.stories) {
    if (story.story.scope === "cmt" || story.story.lock !== null) continue;
    const blocks = new Map<number, { readonly anchor: AnchorId; readonly text: string }>();
    story.story.blocks.forEach((b, i) => {
      const anchor = story.anchors[i];
      if (b.source.k === "p" && b.body.k === "text" && anchor !== undefined)
        blocks.set(b.source.para.at, { anchor, text: b.body.text });
    });
    const touched = new Set<number>();
    const n = host.wdoc.stories.find((x) => x.part === story.story.part)?.named;
    if (n === undefined) continue;
    const splices: XmlSplice[] = [];
    for (let el = 0; el < n.t.count; el++) {
      if (n.name[el] !== "w:r" || n.t.kind[el] !== TOKEN.start) continue;
      const rPr = child(n, el, "w:rPr");
      const lang = rPr < 0 ? -1 : child(n, rPr, "w:lang");
      const p = paragraphOf(n, el);
      if (lang < 0 || attr(n, lang, "w", "val") !== change.from || !blocks.has(p)) continue;
      const next = nextRunProps(n, el, {}).replace(
        n.t.source.slice(elementRange(n.t, lang).from, elementRange(n.t, lang).to),
        relabelled(n, lang, change.to),
      );
      const written = changeProperties(n, el, "w:rPr", next, host.ids, host.ctx.stamp);
      if (!written.ok) continue;
      splices.push(written.splice);
      touched.add(p);
    }
    if (splices.length > 0) host.part(story.story.part).splices.push(...splices);
    for (const p of touched) {
      const b = blocks.get(p);
      if (b !== undefined)
        host.effect.formatted.push({ op: plan.op, anchor: b.anchor, what: "run", text: b.text });
    }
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
      before: change.from,
      after: change.to,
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

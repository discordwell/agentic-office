// What a decision of tracked changes leaves beside the words of fields, brought in step as Word keeps it. The data that
// fields are tied to: a rejection gives a field its old words back, and data left with the new ones would put those in
// again as Word opens the file. The day a date's control keeps. And the flag of a hint, of which Word records no change.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { dateOf } from "../constructs/date.ts";
import { fullDate } from "../constructs/write-fill.ts";
import { partXml, replaceParts } from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { wAt } from "../revisions/write/xml.ts";
import type { ControlProps } from "../wml/index.ts";
import { spliceXml, type XmlSplice } from "../xml/index.ts";
import { formFields, heldFor, shownFrom, textIn, WRITTEN, type FieldSite, type FormField } from "./find.ts";
import { hintFlag } from "./write.ts";

/** The words of a prompt as Office's own templates write one, "[Document title]", where nothing else in the file says so. */
const PROMPT = /^(?:\s*\[[^[\]]+\])+\s*$/u;

const propsOf = (site: FieldSite): ControlProps | null => (site.is.k === "field" ? null : site.is.props);

/** What the data would hold for what a field reads. */
function heldBy(f: FormField): string {
  const text = textIn(f);
  if (f.kind !== "date" || typeof text !== "string" || text === "") return heldFor(f, text, undefined);
  // A tracked value leaves the control the day it had (resolve.ts), with the time that no pattern shows.
  const full = f.sites.flatMap((s) => propsOf(s)?.date?.full ?? [])[0];
  if (full !== undefined && shownFrom(f, full).value === text) return heldFor(f, text, full.slice(0, 10)).replace(/T00:00:00$/u, full.slice(10).replace(/^T00:00:00Z$/u, "T00:00:00"));
  return heldFor(f, text, dateOf(text, { format: f.pattern ?? "", lid: f.lid })?.full.slice(0, 10));
}

/** What most of these would have the data hold, and of as many the first. */
function mostHeld(all: readonly FormField[]): string {
  const by = [...Map.groupBy(all.map(heldBy), (x) => x)].sort(([, a], [, b]) => b.length - a.length);
  return by[0]?.[0] ?? "";
}

/** `after`, what a decision made of `before`, with all that goes with the words of the fields it changed. */
export function dataDecided(before: OpenDocument, after: OpenDocument): { readonly doc: OpenDocument; readonly parts: readonly PartName[] } {
  const found = formFields(after);
  if (found.length === 0) return { doc: after, parts: [] };
  const was = new Map(formFields(before).map((f) => [f.key, f] as const));
  const fields = found.map((f): FormField => {
    const text = textIn(f);
    return f.hint === null && f.kind !== "tick" && was.get(f.key)?.hint === null && typeof text === "string" && textIn(was.get(f.key) ?? f) !== text && PROMPT.test(text) ? { ...f, hint: text } : f;
  });
  const changed = (f: FormField): boolean => {
    const old = was.get(f.key);
    return old !== undefined && (textIn(old) !== textIn(f) || (old.hint === null) !== (f.hint === null));
  };
  const parts = new Map(viewOf(after).stories.map((s) => [s.scope, s.part] as const));
  const splices = new Map<PartName, XmlSplice[]>();
  const put = (part: PartName | undefined, some: readonly XmlSplice[]): void => {
    if (part !== undefined && some.length > 0) splices.set(part, [...(splices.get(part) ?? []), ...some]);
  };
  for (const f of fields)
    for (const site of f.hint !== null && changed(f) ? f.sites : []) {
      const props = propsOf(site);
      if (props !== null && props.pr >= 0 && !props.placeholder) put(parts.get(site.scope), [hintFlag(site.n, props, wAt(site.n.t, props.pr))]);
    }
  const tied = fields.filter((f) => f.tie !== null && WRITTEN.has(f.shut));
  for (const all of Map.groupBy(tied, (f) => f.tie?.key ?? "").values()) {
    const [first] = all;
    if (first === undefined || first.tie === null || !all.some(changed)) continue;
    const { tie } = first;
    const agree = all.filter((f) => shownFrom(f, tie.held).value === textIn(f));
    if (agree.length === 0) {
      const held = mostHeld(all);
      if (held !== tie.held) put(tie.part, tie.splices(held));
      continue;
    }
    const day = /^\d{4}-\d\d-\d\d(?=T|$)/u.exec(tie.held)?.[0];
    for (const f of day === undefined ? [] : agree)
      for (const site of f.sites) {
        const props = propsOf(site);
        const full = props?.date?.full ?? null;
        if (props !== null && full !== null && full.slice(0, 10) !== day && !(was.get(f.key) !== undefined && !changed(f))) put(parts.get(site.scope), fullDate(site.n, props, `${day}T00:00:00Z`));
      }
  }
  const edits = [...splices].flatMap(([part, some]) => {
    const read = partXml(after, part);
    return read?.ok === true ? [{ part, text: spliceXml(read.xml.text, some) }] : [];
  });
  const r = edits.length === 0 ? null : replaceParts(after, edits);
  return r?.ok === true ? { doc: r.doc, parts: edits.map((e) => e.part) } : { doc: after, parts: [] };
}

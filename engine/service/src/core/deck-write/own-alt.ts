// The alternative text that ao gives a chart it makes, "Column chart of Boats by month": its kinds and its title. Where a
// chart has just that, a write that gives the chart another title or kind has it follow, as nobody worded it. What a
// person worded otherwise stays as it is.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { readChart, type ChartRead } from "../charts/index.ts";
import { partXml, replaceParts } from "../opc/index.ts";
import type { DeckState } from "../pieces/state.ts";
import { readDeck, type PieceModel } from "../pml/index.ts";
import { kid, P } from "../pml/xml.ts";
import { attributesOf } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";

export function ownAlt(kinds: readonly string[], title: string | null): string {
  const words = [...new Set(kinds)].join(" and ");
  return `${words.charAt(0).toUpperCase()}${words.slice(1)} chart${title === null ? "" : ` of ${title}`}`;
}

const altFor = ({ plots, title, titleDeleted }: ChartRead): string =>
  ownAlt(plots.map((p) => p.words.replace(/^(?:clustered|stacked|100% stacked) /u, "")), titleDeleted ? null : (title?.text ?? null));

const chartsIn = (pieces: readonly PieceModel[]): PieceModel[] => pieces.flatMap((p) => (p.kind === "chart" ? [p] : chartsIn(p.children)));

/** The state after a write that changed `parts` of `was`, with the alternative texts that follow and the parts they are in; a string is a fault. */
export function altsFollowed(was: DeckState, next: DeckState, parts: readonly PartName[]): { readonly state: DeckState; readonly parts: readonly PartName[] } | string {
  const changed = new Set(parts);
  const readIn = (doc: OpenDocument, part: PartName): ChartRead | null => {
    const x = partXml(doc, part);
    return x?.ok === true ? readChart(x.xml.tokens) : null;
  };
  const splices = new Map<PartName, XmlSplice[]>();
  for (const slide of next.deck.slides)
    for (const p of chartsIn(slide.pieces)) {
      const part = p.kept?.parts[0];
      const [old, now, x] = part === undefined || !changed.has(part) ? [null, null, undefined] : [readIn(was.doc, part), readIn(next.doc, part), partXml(next.doc, slide.part)];
      if (old === null || now === null || x?.ok !== true || p.alt !== altFor(old) || altFor(now) === p.alt) continue;
      const t = x.xml.tokens;
      const c = kid(t, kid(t, p.src.token, "nvGraphicFramePr", P) ?? p.src.token, "cNvPr", P);
      const descr = c === undefined ? undefined : attributesOf(t, c).find((a) => a.name === "descr");
      if (descr !== undefined) splices.set(slide.part, [...(splices.get(slide.part) ?? []), { from: descr.valueStart, to: descr.valueEnd, text: escapeAttribute(altFor(now), '"') }]);
    }
  if (splices.size === 0) return { state: next, parts };
  const written = replaceParts(next.doc, [...splices].map(([part, own]) => {
    const x = partXml(next.doc, part);
    return { part, text: spliceXml(x?.ok === true ? x.xml.text : "", own) };
  }));
  if (!written.ok) return `the alternative text of a chart: ${written.refusal.reason} ${written.refusal.detail}`;
  const read = readDeck(written.doc);
  return read.ok ? { state: { ...next, doc: written.doc, deck: read.model }, parts: [...new Set([...parts, ...splices.keys()])] } : `the alternative text of a chart: ${read.refusal.reason} ${read.refusal.detail}`;
}

// A chart piece's change between two drafts as a person would say it: series and categories matched by name, so a
// quarter rolled forward reads "series "Q3 2026" added, series "Q1 2026" removed"; one gone and one come at the same
// place with the same points reads as renamed; a kept series whose points moved says how many.
import type { DeckChangedUnit, OpenDocument } from "@agentic-office/contracts";
import type { ToolActor } from "@agentic-office/types";
import { readChart, type ChartRead } from "../charts/index.ts";
import { partXml } from "../opc/index.ts";
import { chartTexts } from "../pieces/chart.ts";
import type { Unit } from "../deck-write/units.ts";
import type { PieceModel } from "../pml/index.ts";
import type { DeckState } from "./deck-units.ts";

const q = (s: string | null): string => `"${s ?? ""}"`;
const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;

function readOf(doc: OpenDocument, p: PieceModel): ChartRead | null {
  const part = p.kind === "chart" ? p.kept?.parts[0] : undefined;
  const x = part === undefined ? undefined : partXml(doc, part);
  return x?.ok === true ? readChart(x.xml.tokens) : null;
}

interface Named {
  readonly name: string;
  readonly at: number;
  readonly key: string;
}

/** Names gone and come, paired as renames where they sit at the same place and hold the same points. */
function namedDiff(kind: string, was: readonly Named[], now: readonly Named[]): string[] {
  const gone = was.filter((a) => !now.some((b) => b.name === a.name));
  const come = now.filter((b) => !was.some((a) => a.name === b.name));
  const out: string[] = [];
  const renamed = new Set<Named>();
  for (const a of gone) {
    const b = come.find((x) => !renamed.has(x) && x.at === a.at && x.key === a.key);
    if (b === undefined) continue;
    renamed.add(a).add(b);
    out.push(`${kind} ${q(a.name)} renamed ${q(b.name)}`);
  }
  out.push(...come.filter((b) => !renamed.has(b)).map((b) => `${kind} ${q(b.name)} added`));
  out.push(...gone.filter((a) => !renamed.has(a)).map((a) => `${kind} ${q(a.name)} removed`));
  return out;
}

function seriesOf(r: ChartRead): Named[] {
  return r.series.map((s, at) => ({
    name: s.name?.text ?? `series ${at + 1}`,
    at,
    key: JSON.stringify(s.values.points),
  }));
}

function categoriesOf(r: ChartRead): Named[] {
  const c = r.series[0]?.categories;
  return (c?.points ?? []).map((p, at) => ({
    name: p === null ? "" : String(p),
    at,
    key: JSON.stringify(r.series.map((s) => s.values.points[at] ?? null)),
  }));
}

/** Each kept series whose points changed: "series "Q2 2026": 3 values changed". */
function valueLines(was: ChartRead, now: ChartRead): string[] {
  const cats = (r: ChartRead): string[] =>
    (r.series[0]?.categories.points ?? []).map((p) => (p === null ? "" : String(p)));
  const cw = cats(was);
  const cn = cats(now);
  return now.series.flatMap((s, i) => {
    const name = s.name?.text ?? `series ${i + 1}`;
    const old = was.series.find((x, j) => (x.name?.text ?? `series ${j + 1}`) === name);
    if (old === undefined) return [];
    const changed = cn.filter((c, k) => {
      const j = cw.indexOf(c);
      return j >= 0 && (old.values.points[j] ?? null) !== (s.values.points[k] ?? null);
    }).length;
    return changed === 0 ? [] : [`series ${q(name)}: ${plural(changed, "value")} changed`];
  });
}

const textAt = (texts: readonly { place: string; text: string }[] | null, place: string) =>
  texts?.find((t) => t.place === place)?.text ?? null;

/** What changed in a chart, in words; empty when it draws and says the same. */
export function chartDiff(
  base: OpenDocument,
  u: PieceModel,
  draft: OpenDocument,
  v: PieceModel,
): string[] {
  const was = readOf(base, u);
  const now = readOf(draft, v);
  if (was === null || now === null) return [];
  const tw = chartTexts(base, u);
  const tn = chartTexts(draft, v);
  const reworded = ["title", "category axis title", "value axis title", "alt text"].flatMap(
    (place) =>
      textAt(tw, place) === textAt(tn, place)
        ? []
        : [`${place} ${textAt(tn, place) === null ? "removed" : "reworded"}`],
  );
  const labels = (t: typeof tw): string =>
    JSON.stringify((t ?? []).filter((x) => / label \d+$/u.test(x.place)));
  return [
    ...(was.plots.map((p) => p.words).join() === now.plots.map((p) => p.words).join()
      ? []
      : [`now a ${now.plots.map((p) => p.words).join(" and ")} chart`]),
    ...reworded,
    ...namedDiff("series", seriesOf(was), seriesOf(now)),
    ...namedDiff("category", categoriesOf(was), categoriesOf(now)),
    ...valueLines(was, now),
    ...(labels(tw) === labels(tn) ? [] : ["data labels reworded"]),
  ];
}

/** The chart's words and points now, a line each: what a claim's `now` may quote. */
export function chartWordsNow(doc: OpenDocument, p: PieceModel): string {
  const r = readOf(doc, p);
  const points = (r?.series ?? []).map((s) =>
    s.values.points.map((v) => (v === null ? "" : String(v))).join(" "),
  );
  return [...(chartTexts(doc, p) ?? []).map((t) => t.text), ...points].join("\n");
}

/** "chart: series "Q3 2026" added, series "Q1 2026" removed", for each chart the slide's pairs changed. */
export function chartRowLines(
  base: DeckState,
  draft: DeckState,
  pairs: readonly { was: Unit | null; now: Unit | null }[],
): string[] {
  return pairs.flatMap(({ was, now }) => {
    const u = chartPiece(was);
    const v = chartPiece(now);
    if (was === null && v !== null) return [`chart added: ${addedWords(draft.doc, v)}`];
    const what = u === null || v === null ? [] : chartDiff(base.doc, u, draft.doc, v);
    return what.length === 0 ? [] : [`chart: ${what.join(", ")}`];
  });
}

/** A new chart as a person names it: "column, "Revenue by region", series "Q3 2026"". */
function addedWords(doc: OpenDocument, p: PieceModel): string {
  const r = readOf(doc, p);
  if (r === null) return "a chart";
  const series = r.series.map((s, i) => q(s.name?.text ?? `series ${i + 1}`)).join(", ");
  return [
    r.plots.map((x) => x.words).join(" and "),
    ...(r.title === null ? [] : [q(r.title.text)]),
    `series ${series}`,
  ].join(", ");
}

const chartPiece = (u: Unit | null) =>
  u !== null && (u.kind === "piece" || u.kind === "member") && u.piece.kind === "chart"
    ? u.piece
    : null;

/** A chart whose words or points changed, with what changed and its words now; null for any other unit. */
export function chartChange(
  base: DeckState,
  draft: DeckState,
  u: Unit | null,
  v: Unit | null,
  actor: ToolActor,
): DeckChangedUnit[] | null {
  const a = chartPiece(u);
  const b = chartPiece(v);
  if (a === null || b === null || v === null) return null;
  const what = chartDiff(base.doc, a, draft.doc, b);
  if (what.length === 0) return null;
  return [
    {
      change: "chart",
      anchor: v.anchor,
      slide: v.index + 1,
      what,
      text: chartWordsNow(draft.doc, b),
      actor,
    },
  ];
}

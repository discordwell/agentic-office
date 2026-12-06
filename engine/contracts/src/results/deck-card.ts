// The deck's card and check report as they are read: slides first, each changed slide by its number and title with
// what a person would count; then departures added and fixed, the layout defects added, the deck-wide writes, what
// went with a change, what did not land, and a check that should have run and did not.
import type { CallRenderer } from "@agentic-office/tools";
import type { DeckCard } from "../deck/card.ts";
import type { DeckCheckReport } from "../deck/report.ts";
import { plural } from "../view/lines.ts";
import { notDoneText, statementText } from "./check.ts";
import { departureText, fixedText } from "./deck-departure.ts";
import { fit, keep } from "./text.ts";

const ORDER = ["added", "duplicated", "moved", "deleted"] as const;

function headLine(c: DeckCard): string {
  const changed = c.slides.filter((s) => !(ORDER as readonly string[]).includes(s.change)).length;
  const structure = ORDER.flatMap((k) => {
    const n = c.slides.filter((s) => s.change === k).length;
    return n === 0 ? [] : [`${plural(n, "slide")} ${k}`];
  });
  return [
    c.doc,
    changed > 0
      ? `${plural(changed, "slide")} changed`
      : structure.length > 0
        ? "no other slide changed"
        : "no slide changed",
    structure.length === 0 ? "no slide added, moved or deleted" : structure.join(", "),
  ].join(" · ");
}

function slideLine(s: DeckCard["slides"][number]): string {
  const title = s.title.after ?? s.title.before;
  // A relayout's own line names the layouts: 'layout "Title and Content" → "Two Content"'.
  const what = s.change === "edited" || s.change === "relayout" ? [] : [s.change];
  const said = [...what, ...s.lines].join("; ");
  return `Slide ${s.slide}${title === null ? "" : ` "${title}"`}: ${said === "" ? "changed" : said}`;
}

const listed = (label: string, xs: readonly string[]): string[] =>
  xs.length === 0 ? [] : [`${label}: ${xs.join("; ")}`];

/**
 * Departures from the deck's classes and the layout flags a viewer sees (an overflow, an overlap, a piece off the
 * slide, an empty placeholder) are both departures: added and fixed, each where it is. A box that now fits
 * is said on its slide's line instead.
 */
export function renderDeckCard(c: DeckCard): string {
  const added = [
    ...c.departuresAdded.map((d) => `${d.where}: ${departureText(d.departure)}`),
    ...c.layoutAdded.map((f) => `${f.where}: ${f.said}`),
  ];
  const fixed = [
    ...c.departuresFixed.map((d) => `${d.where}: ${fixedText(d.departure)}`),
    ...c.layoutRemoved.map((f) => `${f.where}: ${f.said}`),
  ];
  return [
    headLine(c),
    ...c.slides.map(slideLine),
    `Departures added: ${added.length === 0 ? "none" : added.join("; ")} · Departures fixed: ${fixed.length === 0 ? "none" : fixed.join("; ")}${c.layoutAdded.length === 0 ? " · Layout: no new overflow, overlap or off-slide piece" : ""}`,
    ...listed("Deck-wide", c.deckWide),
    ...listed("Removed with a change", c.removedWith),
    ...listed("Left to fix", c.leftToFix),
    ...(c.notDone.length === 0
      ? []
      : [
          `Not done: ${plural(c.notDone.length, "change")} the agent tried did not land: ${c.notDone.map(notDoneText).join("; ")}.`,
        ]),
    ...(c.notChecked.length === 0 ? [] : [`Not checked: ${c.notChecked.join("; ")}.`]),
  ].join("\n");
}

export function renderDeckCheckReport(
  r: DeckCheckReport,
  budgetChars: number,
  render: CallRenderer,
): string {
  const failing = r.results.flatMap((x) => (x.state === "fail" ? x.statements : []));
  const shown = r.results.flatMap((x) => (x.state !== "fail" ? x.statements : []));
  return fit(
    [
      keep(
        `CHECK "${r.doc}" · draft ${r.draft} · ${r.verdict === "pass" ? "PASS" : "FAIL"} · ran ${r.ran.map((x) => x.replaceAll("_", " ")).join(", ")}`,
      ),
      ...failing.map((s) => keep(`- ${s.kind} · ${render.names(statementText(s))}`)),
      ...shown.map((s) => keep(`listed: ${s.kind} · ${statementText(s)}`)),
      ...renderDeckCard(r.card).split("\n").map(keep),
      keep(`not checked: ${r.notChecked.join("; ")}`),
      keep(`END check · ${r.verdict}`),
    ],
    budgetChars,
  );
}

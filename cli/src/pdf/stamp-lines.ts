// A save's stamps in the receipt's words: each printed or taken out, by its line of notes.md, with where it went when
// it moved in from its edge to keep clear of the page's own text, each page where it lies nearer the edge or that text
// than a stamp keeps with the nearest place that does not, and each page the written file does not read it back on.
import type { PdfApplied, StampFault, StampShift } from "@agentic-office/contracts";
import { pageList, type NoteChange } from "@agentic-office/service/ao/pdf";
import type { Sent } from "./send.ts";

type Fact = PdfApplied["stamps"][number];

const INCH = 72;
const pagesOf = (pages: readonly number[]): string =>
  `${pages.length === 1 ? "page" : "pages"} ${pageList(pages)}`;
const inches = (pt: number): string => `${(Math.abs(pt) / INCH).toFixed(1)} in`;

/** Which way a stamp at `at` moved in from its edge. */
function inward(at: Fact["at"]): string {
  if (at.startsWith("top")) return "down from the page's top edge";
  if (at.startsWith("bottom")) return "up from the page's foot";
  return at === "middle left" ? "in from the page's left edge" : "in from the page's right edge";
}

/** A shift from where a stamp is, in words: "0.3 in up", "0.2 in left and 0.4 in down". */
function shiftWords(s: StampShift): string {
  const parts = [
    Math.abs(s.right) < 2 ? "" : `${inches(s.right)} ${s.right > 0 ? "right" : "left"}`,
    Math.abs(s.down) < 2 ? "" : `${inches(s.down)} ${s.down > 0 ? "down" : "up"}`,
  ].filter((x) => x !== "");
  return parts.length === 0 ? "where it is" : parts.join(" and ");
}

const ROOM = "a quarter inch from the edge and 6 pt from the page's text";

function faultWords(f: Omit<StampFault, "page">): string {
  const near = [
    f.edge === null
      ? null
      : `${Math.max(0, f.edge).toFixed(0)} pt from the page's edge, where a printer can cut it off`,
    f.clear === null ? null : `${f.clear.toFixed(0)} pt from the page's own text or drawings`,
  ].filter((x) => x !== null);
  const free =
    f.free === null
      ? `no place on the page keeps ${ROOM}`
      : `the nearest place that keeps ${ROOM} is ${shiftWords(f.free)}`;
  return `it lies ${near.join(" and ")}: ${free}`;
}

/** Each fault once, with the pages that have it. */
function faultLines(faults: readonly StampFault[]): string[] {
  const byWords = new Map<string, number[]>();
  for (const { page, ...f } of faults) {
    const words = faultWords(f);
    byWords.set(words, [...(byWords.get(words) ?? []), page]);
  }
  return [...byWords].map(([words, pages]) => `  on ${pagesOf(pages)}, ${words}`);
}

const textWords = (s: Fact): string =>
  s.first === s.last ? `"${s.first}"` : `"${s.first}" to "${s.last}"`;

function oneStamp(s: Fact, sent: NoteChange | undefined): string[] {
  const line =
    sent?.line === null || sent?.line === undefined ? "notes.md" : `notes.md line ${sent.line}`;
  const on = pagesOf(s.pages);
  if (s.change === "removed")
    return [
      `${line}: the stamp ${textWords(s)} at the ${s.at} of ${on} taken out`,
      ...(s.unread.length === 0
        ? []
        : [`  the written file still reads it on ${pagesOf(s.unread)}: say so in your reply`]),
    ];
  const moved =
    s.inset < 1
      ? ""
      : `, ${inches(s.inset)} ${inward(s.at)} past the quarter inch, to keep clear of the page's text`;
  return [
    `${line}: a stamp printed at the ${s.at} of ${on} at ${s.size} pt, ${textWords(s)}, as part of the page${moved}`,
    ...faultLines(s.faults),
    ...(s.unread.length === 0
      ? []
      : [`  the written file does not read it back on ${pagesOf(s.unread)}: say so in your reply`]),
  ];
}

/** The receipt's lines for the stamps a save printed or took out, each by the line that asked for it. */
export function stampLines(stamps: Sent<NoteChange>): string[] {
  const a = stamps.applied;
  if (a === null) return [];
  return a.stamps.flatMap((s) => oneStamp(s, stamps.sent[a.asked.findIndex((x) => x.op === s.op)]));
}

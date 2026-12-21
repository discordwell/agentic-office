// A save's stamps in the receipt's words: each printed, changed or taken out, by its line of notes.md, with where it
// went when it moved from its place half an inch from its edge to keep clear of the page's own text, the font it was
// printed in where it changed a stamp in that stamp's place, each page where it lies nearer the edge or that text than
// a stamp keeps with the nearest place that does not, and each page the written file does not read it back on.
import type { PdfApplied, StampFault, StampShift } from "@agentic-office/contracts";
import type { NoteChange } from "@agentic-office/service/ao/pdf";
import { pagesWord, type PagesNow } from "./pages-now.ts";
import type { Sent } from "./send.ts";

type Fact = PdfApplied["stamps"][number];

const INCH = 72;
const inches = (pt: number): string => `${(Math.abs(pt) / INCH).toFixed(1)} in`;

/** Which way a stamp at `at` moved `d` points from its place, inward positive. */
function moved(at: Fact["at"], d: number): string {
  const edge = at.startsWith("top")
    ? ["down", "up", "below the page's top edge"]
    : at.startsWith("bottom")
      ? ["up", "down", "above the page's foot"]
      : at === "middle left"
        ? ["right", "left", "in from the page's left edge"]
        : ["left", "right", "in from the page's right edge"];
  return `${inches(d)} ${d > 0 ? edge[0] : edge[1]} from its place half an inch ${edge[2]}`;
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
function faultLines(faults: readonly StampFault[], now: PagesNow | null): string[] {
  const byWords = new Map<string, number[]>();
  for (const { page, ...f } of faults) {
    const words = faultWords(f);
    byWords.set(words, [...(byWords.get(words) ?? []), page]);
  }
  return [...byWords].map(([words, pages]) => `  on ${pagesWord(pages, now)}, ${words}`);
}

/** The texts a fact has on `pages`, as "X" or "X" to "Y". */
function textWords(s: Fact, pages: readonly number[]): string {
  const texts = pages.map((p) => s.texts[s.pages.indexOf(p)] ?? "");
  const [first, last] = [texts[0] ?? "", texts.at(-1) ?? ""];
  return first === last ? `"${first}"` : `"${first}" to "${last}"`;
}

/**
 * Numbers printed before the same save put the pages in another order or took one out from among them: what the first
 * pages read now, where that is not the run that was printed.
 */
function outOfOrder(s: Fact, now: PagesNow | null): string[] {
  if (now === null || s.change === "removed" || new Set(s.texts).size < 2) return [];
  const read = s.pages
    .flatMap((p, i) => (now.has(p) ? [{ page: now.get(p) ?? 0, text: s.texts[i] ?? "" }] : []))
    .sort((a, b) => a.page - b.page);
  if (read.every((r, i) => r.text === s.texts[i])) return [];
  const first = read.slice(0, 3).map((r) => `page ${r.page} reads "${r.text}"`);
  return [
    `  it was printed before this save changed the pages, so its numbers are not in their order: ${first.join(", ")}${read.length > 3 ? " and so on" : ""}. Take the stamp out of notes.md and save, then stamp the pages as they are now`,
  ];
}

function oneStamp(s: Fact, sent: NoteChange | undefined, now: PagesNow | null): string[] {
  const line =
    sent?.line === null || sent?.line === undefined ? "notes.md" : `notes.md line ${sent.line}`;
  const unread =
    s.unread.length === 0
      ? []
      : [
          `  the written file ${s.change === "added" ? "does not read it back" : "still reads it"} on ${pagesWord(s.unread, now)}: say so in your reply`,
        ];
  if (s.pages.length === 0) return [];
  if (s.change === "removed")
    return [
      `${line}: the stamp ${textWords(s, s.pages)} at the ${s.at} of ${pagesWord(s.pages, now)} taken out`,
      ...unread,
    ];
  const there = new Set(s.inPlace.flatMap((g) => g.pages));
  const fresh = s.pages.filter((p) => !there.has(p));
  const away =
    Math.abs(s.move) < 1 ? "" : `, ${moved(s.at, s.move)}, to keep clear of the page's text`;
  return [
    ...(fresh.length === 0
      ? []
      : [
          `${line}: a stamp printed at the ${s.at} of ${pagesWord(fresh, now)} at ${s.size} pt, ${textWords(s, fresh)}, as part of the page${away}`,
        ]),
    ...s.inPlace.map(
      (g) =>
        `${line}: the stamp at the ${s.at} of ${pagesWord(g.pages, now)} now reads ${textWords(s, g.pages)}, at ${s.size} pt in its own place, ${g.font === g.was ? `in its own font, ${g.font}` : `in ${g.font}, since its own font, ${g.was}, lacks the new text`}`,
    ),
    ...outOfOrder(s, now),
    ...faultLines(s.faults, now),
    ...unread,
  ];
}

/** The receipt's lines for the stamps a save printed, changed or took out, each by the line that asked for it. */
export function stampLines(stamps: Sent<NoteChange>, now: PagesNow | null): string[] {
  const a = stamps.applied;
  if (a === null) return [];
  return a.stamps.flatMap((s) => oneStamp(s, stamps.sent[a.asked.findIndex((x) => x.op === s.op)], now));
}

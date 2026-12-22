// A section's page setup as its w:sectPr gives it: the page's size, margins and text columns in twips, how the
// section starts, and the header and footer kinds it names itself. A missing w:pgSz or w:pgMar reads as Word's own
// default, a Letter page with 1-inch margins (ECMA-376 17.6.13).
import type { SectionStart } from "@agentic-office/types";
import { attr, child, children, intAttr, toggleOn, wVal, type Named } from "./names.ts";

export interface Margins {
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly left: number;
}
export interface SectionSetup {
  /** The page as it lies, in twips. */
  readonly width: number;
  readonly height: number;
  readonly margins: Margins;
  readonly columns: number;
  /** How this section starts after the one before it (w:type, next page when absent). */
  readonly start: SectionStart | "nextColumn";
  /** The header and footer references it names itself: "hdr default", "ftr first". */
  readonly refs: readonly string[];
  /** Word's Different First Page (w:titlePg). */
  readonly firstPage: boolean;
  /** The number its first page shows where it restarts its page numbers (w:pgNumType w:start); null: they go on. */
  readonly numbersFrom: number | null;
}

/** The papers of ISO 216 named by name, short side then long, in twips. */
export const ISO_PAPERS: readonly (readonly [string, number, number])[] = [
  ["A3", 16838, 23811],
  ["A4", 11906, 16838],
  ["A5", 8391, 11906],
];
/** Whether a page of these sides, the short one first, is this paper, to a point. */
export const isPaper = (short: number, long: number, s: number, l: number): boolean =>
  Math.abs(s - short) <= 20 && Math.abs(l - long) <= 20;

/** Whether the body's last section is on a paper of ISO 216: a metric page, whose lengths show in mm. */
export function metricPage(body: Named): boolean {
  const last = sectionProps(body).at(-1);
  if (last === undefined) return false;
  const { width, height } = setupOf(body, last);
  const [short, long] = [Math.min(width, height), Math.max(width, height)];
  return ISO_PAPERS.some(([, s, l]) => isPaper(short, long, s, l));
}

const STARTS: ReadonlySet<string> = new Set([
  "nextPage",
  "continuous",
  "evenPage",
  "oddPage",
  "nextColumn",
]);
const REFERENCES: Readonly<Record<string, string>> = {
  "w:headerReference": "hdr",
  "w:footerReference": "ftr",
};

/** Every section's properties in document order: each paragraph's w:sectPr, then the body's last one. */
export function sectionProps(n: Named): number[] {
  const out: number[] = [];
  for (let i = 0; i < n.t.count; i++)
    if (n.name[i] === "w:sectPr" && n.name[n.t.parent[i] ?? -1] !== "w:sectPrChange") out.push(i);
  return out;
}

/** The references of a section's properties, by token. */
export const referencesOf = (n: Named, sect: number): number[] =>
  children(n, sect).filter((c) => REFERENCES[n.name[c] ?? ""] !== undefined);

/** One section's page setup. */
export function setupOf(n: Named, sect: number): SectionSetup {
  const size = child(n, sect, "w:pgSz");
  const mar = child(n, sect, "w:pgMar");
  const cols = child(n, sect, "w:cols");
  const type = child(n, sect, "w:type");
  const numbers = child(n, sect, "w:pgNumType");
  const from = numbers < 0 ? null : intAttr(n, numbers, "w", "start");
  const twips = (el: number, local: string, fallback: number): number =>
    el < 0 ? fallback : Math.abs(intAttr(n, el, "w", local) ?? fallback);
  const start = type < 0 ? "nextPage" : (wVal(n, type) ?? "nextPage");
  return {
    width: twips(size, "w", 12240),
    height: twips(size, "h", 15840),
    margins: {
      top: twips(mar, "top", 1440),
      right: twips(mar, "right", 1440),
      bottom: twips(mar, "bottom", 1440),
      left: twips(mar, "left", 1440),
    },
    columns: cols < 0 ? 1 : Math.max(1, intAttr(n, cols, "w", "num") ?? 1),
    start: STARTS.has(start) ? (start as SectionSetup["start"]) : "nextPage",
    refs: referencesOf(n, sect).map(
      (r) => `${REFERENCES[n.name[r] ?? ""]} ${attr(n, r, "w", "type") ?? "default"}`,
    ),
    firstPage: child(n, sect, "w:titlePg") >= 0 && toggleOn(n, child(n, sect, "w:titlePg")),
    numbersFrom: from === null || from < 0 ? null : from,
  };
}

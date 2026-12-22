// Each section's page setup as the folder shows it: in the [ ] of the line where the section ends, its ⟦section
// break⟧ line or the body's last line, ⟦end of the document⟧, in words a save reads back (diff/sections.ts): the
// paper and how it lies, the margins, the text columns where more than one, Different First Page where set, and, after
// the first section, whether the header and footer it shows are its own or the section before's
// (core/wml/sections.ts); where it restarts its page numbers, the number its first page shows. A break says how the
// section after it starts.
import type { StoryPlace } from "@agentic-office/contracts";
import { advice, both, fact, type GuideLine } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import {
  sectionProps,
  setupOf,
  type Margins,
  type Named,
  type SectionSetup,
} from "../../../core/index.ts";

export interface SectionLine {
  readonly words: readonly string[];
  /** How the section after it starts, as its ⟦section break · …⟧ says it. */
  readonly start: string;
}
export interface SectionLines {
  readonly marks: ReadonlyMap<AnchorId, SectionLine>;
  readonly last: SectionLine;
}

/** The paper sizes named by name, short side then long, in twips. */
export const PAPERS: readonly (readonly [string, number, number])[] = [
  ["A3", 16838, 23811],
  ["A4", 11906, 16838],
  ["A5", 8391, 11906],
  ["Letter", 12240, 15840],
  ["Legal", 12240, 20160],
];
export const START_WORDS: Readonly<Record<SectionSetup["start"], string>> = {
  nextPage: "next page",
  continuous: "continuous",
  evenPage: "even page",
  oddPage: "odd page",
  nextColumn: "next column",
};

/** Points to one decimal place. */
const pt = (twips: number): string => String(Math.round(twips / 2) / 10);

/** Word's Different First Page (w:titlePg): the section's first page draws its own header and footer. */
export const FIRST_PAGE = "different first page";
/** Before the number its first page shows, where the section restarts its page numbers (w:pgNumType w:start). */
export const NUMBERS_FROM = "page numbers from";

/** "A4 portrait", or the page's width and height in points and how it lies. */
export function paperWords(width: number, height: number): string {
  const [short, long] = [Math.min(width, height), Math.max(width, height)];
  const named = PAPERS.find(([, s, l]) => Math.abs(s - short) <= 20 && Math.abs(l - long) <= 20);
  const size = named === undefined ? `${pt(width)} × ${pt(height)} pt` : named[0];
  return `${size} ${width > height ? "landscape" : "portrait"}`;
}

/** Whether the body's last section is on a paper of ISO 216 (A3, A4, A5): a metric page, whose lengths show in mm. */
export function metricPage(n: Named): boolean {
  const last = sectionProps(n).at(-1);
  if (last === undefined) return false;
  const s = setupOf(n, last);
  return /^A\d /u.test(paperWords(s.width, s.height));
}

export function marginWords(m: Margins): string {
  if ([m.right, m.bottom, m.left].every((x) => x === m.top)) return `margins ${pt(m.top)} pt`;
  return `margins ${pt(m.top)} pt top, ${pt(m.right)} pt right, ${pt(m.bottom)} pt bottom, ${pt(m.left)} pt left`;
}

/** What a section shows of headers and of footers: the section before's (true) or its own; absent where none. */
interface Shows {
  hdr?: boolean;
  ftr?: boolean;
}
const WORDS = { hdr: "header", ftr: "footer" } as const;
type Stories = readonly { readonly scope: string; readonly shows?: readonly StoryPlace[] }[];

/** Each section's Shows, by its number from 1, as the core's places of each header and footer story say it. */
function showsOf(stories: Stories): Map<number, Shows> {
  const out = new Map<number, Shows>();
  for (const s of stories) {
    const which = s.scope.startsWith("hdr") ? "hdr" : s.scope.startsWith("ftr") ? "ftr" : null;
    if (which === null) continue;
    for (const p of s.shows ?? []) {
      const at = out.get(p.section) ?? {};
      at[which] = (at[which] ?? true) && p.linked;
      out.set(p.section, at);
    }
  }
  return out;
}

/** A section's link words, for only the kinds it shows. */
function linkWords(s: Shows | undefined): string[] {
  const kinds = (["hdr", "ftr"] as const).filter((k) => s?.[k] !== undefined);
  if (kinds.length === 2 && s?.hdr === s?.ftr)
    return [s?.hdr === true ? "header and footer as the section before" : "own header and footer"];
  return kinds.map((k) =>
    s?.[k] === true ? `${WORDS[k]} as the section before` : `own ${WORDS[k]}`,
  );
}

/** Each section break's line words by its mark's anchor, and the last section's; undefined for a body with none. */
export function sectionLines(
  n: Named,
  marks: readonly (readonly [AnchorId, number])[],
  stories: Stories,
): SectionLines | undefined {
  const sects = sectionProps(n);
  if (sects.length === 0) return undefined;
  const setups = sects.map((s) => setupOf(n, s));
  const shows = showsOf(stories);
  const lineOf = (i: number): SectionLine => {
    const s = setups[i] as SectionSetup;
    return {
      words: [
        paperWords(s.width, s.height),
        marginWords(s.margins),
        ...(s.columns > 1 ? [`${s.columns} columns`] : []),
        ...(s.firstPage ? [FIRST_PAGE] : []),
        ...(s.numbersFrom === null ? [] : [`${NUMBERS_FROM} ${s.numbersFrom}`]),
        ...(i > 0 ? linkWords(shows.get(i + 1)) : []),
      ],
      start: START_WORDS[setups[i + 1]?.start ?? "nextPage"],
    };
  };
  const index = new Map(sects.map((s, i) => [s, i] as const));
  const out = new Map<AnchorId, SectionLine>();
  for (const [anchor, sect] of marks) {
    const i = index.get(sect);
    if (i !== undefined) out.set(anchor, lineOf(i));
  }
  return { marks: out, last: lineOf(sects.length - 1) };
}

/**
 * README's sentences on sections, in general words: where a save sets a section's page setup, and, where
 * header-footer.md takes edits (`ownable`), that own words there give a section its own header or footer
 * (diff/sections.ts), that a placement line there makes one a section lacks (diff/made.ts), and the page fields it may
 * type (diff/copies.ts). The guide has a length cap, so the second is the first with words cut to pay for it.
 */
export const sectionsSaid = (ownable: boolean): GuideLine =>
  ownable
    ? both(
        fact(
          "A section's page setup is in the [ ] of its ⟦section break⟧ or ⟦end of the document⟧ line: landscape turns its margins. A new ⟦section break · next page⟧ line ends a section, same header and footer; own footer or own header copies it to header-footer.md",
        ),
        advice(" if asked"),
        fact(
          ", where [section 1 · header] makes one, ⟦field PAGE⟧ of ⟦field NUMPAGES⟧ its numbers.",
        ),
      )
    : fact(
        "A section's page setup is in the [ ] of its ⟦section break⟧ or ⟦end of the document⟧ line: landscape turns its margins. A new ⟦section break · next page⟧ line ends a section, same header and footer. Deleting one joins the two.",
      );

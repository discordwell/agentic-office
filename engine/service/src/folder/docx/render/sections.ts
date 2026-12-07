// Each section's page setup as the folder shows it: in the [ ] of the line where the section ends, its ⟦section
// break⟧ line or the body's last line, ⟦end of the document⟧, in words a save reads back (diff/sections.ts): the
// paper and how it lies, the margins, the text columns where more than one, and, after the first section, whether its
// header and footer are its own or the section before's. A break says how the section after it starts.
import type { AnchorId } from "@agentic-office/types";
import {
  attr,
  referencesOf,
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

/** "A4 portrait", or the page's width and height in points and how it lies. */
export function paperWords(width: number, height: number): string {
  const [short, long] = [Math.min(width, height), Math.max(width, height)];
  const named = PAPERS.find(([, s, l]) => Math.abs(s - short) <= 20 && Math.abs(l - long) <= 20);
  const size = named === undefined ? `${pt(width)} × ${pt(height)} pt` : named[0];
  return `${size} ${width > height ? "landscape" : "portrait"}`;
}

export function marginWords(m: Margins): string {
  if ([m.right, m.bottom, m.left].every((x) => x === m.top)) return `margins ${pt(m.top)} pt`;
  return `margins ${pt(m.top)} pt top, ${pt(m.right)} pt right, ${pt(m.bottom)} pt bottom, ${pt(m.left)} pt left`;
}

type Refs = ReadonlyMap<string, string>;

/** A section's own header and footer references: "hdr default" to its relationship id. */
function refsOf(n: Named, sect: number): Refs {
  return new Map(
    referencesOf(n, sect).map((r) => [
      `${n.name[r] === "w:headerReference" ? "hdr" : "ftr"} ${attr(n, r, "w", "type") ?? "default"}`,
      attr(n, r, "r", "id") ?? "",
    ]),
  );
}

/** Whether a section's headers (or footers) are the section before's: it names none, or only the same parts. */
const follows = (own: Refs, before: Refs, kind: string): boolean =>
  [...own].every(([key, id]) => !key.startsWith(kind) || before.get(key) === id);

function linkWords(own: Refs, before: Refs): string[] {
  const header = follows(own, before, "hdr");
  const footer = follows(own, before, "ftr");
  if (header && footer) return ["header and footer as the section before"];
  if (!header && !footer) return ["own header and footer"];
  return header
    ? ["header as the section before", "own footer"]
    : ["own header", "footer as the section before"];
}

/** Each section break's line words by its mark's anchor, and the last section's; undefined for a body with none. */
export function sectionLines(
  n: Named,
  marks: readonly (readonly [AnchorId, number])[],
): SectionLines | undefined {
  const sects = sectionProps(n);
  if (sects.length === 0) return undefined;
  const setups = sects.map((s) => setupOf(n, s));
  const refs = sects.map((s) => refsOf(n, s));
  const any = refs.some((r) => r.size > 0);
  // What each section shows: its own references over those it follows.
  const shown: Refs[] = [];
  refs.forEach((r, i) => shown.push(new Map([...(shown[i - 1] ?? []), ...r])));
  const lineOf = (i: number): SectionLine => {
    const s = setups[i] as SectionSetup;
    return {
      words: [
        paperWords(s.width, s.height),
        marginWords(s.margins),
        ...(s.columns > 1 ? [`${s.columns} columns`] : []),
        ...(i > 0 && any ? linkWords(refs[i] ?? new Map(), shown[i - 1] ?? new Map()) : []),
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
 * (diff/sections.ts). The guide has a length cap, so the second is the first with words cut to pay for it.
 */
export const sectionsSaid = (ownable: boolean): string =>
  ownable
    ? "A section's page setup is in the [ ] of the line where it ends, its ⟦section break⟧ or ⟦end of the document⟧: landscape turns its margins too; own footer or own header copies the one before into header-footer.md, to edit. A new [landscape] ⟦section break · next page⟧ line ends a section there, the next lines on a new page; deleting one joins it to the next."
    : "A section's page setup is in the [ ] of the line where it ends, its ⟦section break⟧ or ⟦end of the document⟧; set landscape and its margins rotate with it. A new [landscape] ⟦section break · next page⟧ line ends a section there, the next lines on a new page, same header and footer; deleting a ⟦section break⟧ line joins its section to the next.";

// A section's line in a save: a changed [ ] on a ⟦section break⟧ line or on the body's last line, ⟦end of the
// document⟧, is a set_section of that section; a new ⟦section break⟧ line is a new break (NewBlock.section), written
// where its run's insert goes (walk.ts). Link words are read against what the line's part shows once the save's
// breaks are made (section-plan.ts): own words where it would show the one before's ask for its own.
import type {
  FolderChange,
  FolderLine,
  FolderProblem,
  FolderSwitches,
} from "@agentic-office/contracts/folder";
import type { AnchorId, NewBlock, PageSetup, SectionStart } from "@agentic-office/types";
import { END_LINE, SECTION_LINE } from "../parse/line.ts";
import type { BaseView } from "./base.ts";
import { lineText } from "./line.ts";
import { problem, type Refusal } from "./problems.ts";
import { readFolderFile } from "./read.ts";
import type { Links } from "./section-plan.ts";
import { asSetup, changedSetup, readSetupWords, type SetupWords } from "./section-words.ts";

export type Fixed = Extract<FolderLine, { kind: "fixed" }>;
export const isSectionLine = (l: FolderLine): l is Fixed =>
  l.kind === "fixed" && SECTION_LINE.test(l.raw);
export const isEndLine = (l: FolderLine): l is Fixed => l.kind === "fixed" && l.raw === END_LINE;

const refusal = (said: string): Refusal => ({
  code: "not_expressible",
  capability: "format_change",
  said,
});

const FORMS =
  "a paper and how it lies (A4 portrait, Letter landscape, 595 × 842 pt), margins 72 pt or margins 72 pt top, 54 pt right, 72 pt bottom, 54 pt left, 2 columns, page numbers from 1, own footer (own header, own header and footer) or footer as the section before";

/** A line's [ ] as a page setup, or the refusal of its first word that is none. */
function wordsOf(line: Fixed): { readonly words: SetupWords } | { readonly refused: Refusal } {
  const r = readSetupWords(line.meta ?? []);
  return r.wrong === null
    ? { words: r.words }
    : { refused: refusal(`[${r.wrong}] is not a page setup a save can write: write ${FORMS}.`) };
}

export interface SectionOut {
  readonly change: FolderChange | null;
  readonly problem: FolderProblem | null;
}

/**
 * A section line's [ ] against its base line's, as the set_section it asks of the section that holds `anchor`; its
 * link words against `links`, what its part shows once the save's breaks are made, where the plan has them.
 */
export function setupChange(
  line: Fixed,
  was: Fixed | undefined,
  anchor: AnchorId,
  links?: Links,
): SectionOut {
  const now = wordsOf(line);
  const instead = was === undefined ? null : lineText(was);
  if ("refused" in now)
    return { change: null, problem: problem(now.refused, line.at, lineText(line), instead) };
  const base: SetupWords = was === undefined ? {} : readSetupWords(was.meta ?? []).words;
  const { header: _header, footer: _footer, ...page } = base;
  const before = links === undefined ? base : { ...page, ...links };
  const fields = changedSetup(before, now.words);
  if (Object.keys(fields).length === 0) return { change: null, problem: null };
  return {
    change: {
      c: "format",
      anchor,
      at: line.at,
      ops: [{ op: "set_section", anchor, ...fields }],
    },
    problem: null,
  };
}

/**
 * The base's last line, ⟦end of the document⟧, and the body's last block, which names the last section. The line is in
 * the last body file that holds any: one whose blocks a save took out stays in the turn, empty (render/split.ts).
 */
export function endOfBase(
  view: BaseView,
): { readonly line: Fixed; readonly anchor: AnchorId } | null {
  const file = view.files.get("body")?.findLast((f) => f.text.trim() !== "");
  const line =
    file === undefined ? undefined : readFolderFile(file, file.text).lines.find(isEndLine);
  const last = view.groups.get("body")?.at(-1);
  return line === undefined || last === undefined ? null : { line, anchor: last.anchor };
}

const STARTS: Readonly<Record<string, SectionStart>> = {
  "next page": "nextPage",
  continuous: "continuous",
  "even page": "evenPage",
  "odd page": "oddPage",
};

/** How the section after a ⟦section break · …⟧ starts by the line's words, or why they name none. */
export function startOf(raw: string): { readonly start: SectionStart } | { readonly refused: Refusal } {
  const typed = SECTION_LINE.exec(raw)?.[1]?.trim().toLowerCase();
  const start = typed === undefined ? "nextPage" : STARTS[typed];
  return start !== undefined
    ? { start }
    : {
        refused: refusal(
          `⟦section break · ${typed ?? ""}⟧ says only how the next section starts: next page, continuous, even page or odd page. A section's page setup goes in the [ ] of the line where it ends, as [landscape] ⟦section break · next page⟧ for a landscape section that ends there.`,
        ),
      };
}

const NEW_NUMBERS =
  "A new ⟦section break⟧ line's [ ] restarts no page numbers in the save that makes it: save the break without page numbers from N, then write it in the [ ] of the break's line. To number the section after the break from N, write it on the line where that section ends.";

/**
 * A new ⟦section break⟧ line as its new block, with the headers and footers its section takes as its own (`own`) or as
 * the one before's (`linked`) once the break is made, its words read against `links`, what its part shows then; or
 * why it is refused.
 */
export function newSection(
  line: Fixed,
  sw: FolderSwitches,
  links: Links,
): { readonly block: NewBlock; readonly links: PageSetup } | { readonly refused: Refusal } {
  if (!sw.expressible.has("set_section"))
    return { refused: refusal("A save cannot add a section break here.") };
  const typed = startOf(line.raw);
  if ("refused" in typed) return typed;
  const words = wordsOf(line);
  if ("refused" in words) return words;
  if (words.words.numbersFrom !== undefined) return { refused: refusal(NEW_NUMBERS) };
  const setup = asSetup(words.words);
  const { own, linked } = changedSetup(links, words.words);
  return {
    block: {
      text: "",
      section: { start: typed.start, ...(Object.keys(setup).length === 0 ? {} : { setup }) },
    },
    links: { ...(own === undefined ? {} : { own }), ...(linked === undefined ? {} : { linked }) },
  };
}

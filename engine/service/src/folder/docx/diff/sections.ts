// A section's line in a save: a changed [ ] on a ⟦section break⟧ line or on the body's last line, ⟦end of the
// document⟧, is a set_section of that section; a new ⟦section break⟧ line is a new break (NewBlock.section), written
// where its run's insert goes (walk.ts). A section's own new header is not built: a new section shows the one before's,
// and a line asking for its own is refused.
import type {
  FolderChange,
  FolderLine,
  FolderProblem,
  FolderSwitches,
} from "@agentic-office/contracts/folder";
import type { AnchorId, NewBlock, SectionStart } from "@agentic-office/types";
import { END_LINE, SECTION_LINE } from "../parse/line.ts";
import type { BaseView } from "./base.ts";
import { lineText } from "./line.ts";
import { problem, type Refusal } from "./problems.ts";
import { readFolderFile } from "./read.ts";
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
  "a paper and how it lies (A4 portrait, Letter landscape, 595 × 842 pt), margins 72 pt or margins 72 pt top, 54 pt right, 72 pt bottom, 54 pt left, 2 columns, and header and footer as the section before";
const OWN_HEADER = refusal(
  "A section cannot be given a header and footer of its own yet: it shows the section before's. Keep [header and footer as the section before], and say in your reply that the header and footer are the ones before.",
);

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

/** A section line's [ ] against its base line's, as the set_section it asks of the section that holds `anchor`. */
export function setupChange(line: Fixed, was: Fixed | undefined, anchor: AnchorId): SectionOut {
  const now = wordsOf(line);
  const instead = was === undefined ? null : lineText(was);
  if ("refused" in now)
    return { change: null, problem: problem(now.refused, line.at, lineText(line), instead) };
  const before = was === undefined ? {} : readSetupWords(was.meta ?? []).words;
  if (now.words.link === "own" && before.link === "linked")
    return { change: null, problem: problem(OWN_HEADER, line.at, lineText(line), instead) };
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

/** The base's last line, ⟦end of the document⟧, and the body's last block, which names the last section. */
export function endOfBase(
  view: BaseView,
): { readonly line: Fixed; readonly anchor: AnchorId } | null {
  const file = view.files.get("body")?.at(-1);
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

/** A new ⟦section break⟧ line as its new block, or why it is refused. */
export function newSection(
  line: Fixed,
  sw: FolderSwitches,
): { readonly block: NewBlock } | { readonly refused: Refusal } {
  if (!sw.expressible.has("set_section"))
    return { refused: refusal("A save cannot add a section break here.") };
  const typed = SECTION_LINE.exec(line.raw)?.[1]?.trim().toLowerCase();
  const start = typed === undefined ? "nextPage" : STARTS[typed];
  if (start === undefined)
    return {
      refused: refusal(
        `⟦section break · ${typed ?? ""}⟧ says only how the next section starts: next page, continuous, even page or odd page. A section's page setup goes in the [ ] of the line where it ends, as [landscape] ⟦section break · next page⟧ for a landscape section that ends there.`,
      ),
    };
  const words = wordsOf(line);
  if ("refused" in words) return words;
  if (words.words.link === "own") return { refused: OWN_HEADER };
  const setup = asSetup(words.words);
  return {
    block: {
      text: "",
      section: { start, ...(Object.keys(setup).length === 0 ? {} : { setup }) },
    },
  };
}

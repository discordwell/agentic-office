// The lines a save left pointing at nothing (contracts/folder pointing.ts): what a reader of Word's pages sees on each
// and what to write to clear it.
import type { FolderNote, LineAt } from "@agentic-office/contracts/folder";
import { plural } from "@agentic-office/contracts/view";
import type { LineOfAnchor } from "./held-lines.ts";

export type LeftPointing = Extract<FolderNote, { readonly note: "left_pointing" }>;

/** "its ⟦field REF⟧ points", "2 ⟦field REF⟧ on it point". */
const fieldsOn = (n: LeftPointing): string =>
  n.count === 1 ? `its ⟦field ${n.what}⟧ points` : `${n.count} ⟦field ${n.what}⟧ on it point`;
const INSTEAD = "write the words it should show in its place, or delete it";

export interface Pointless {
  /** What Word's page shows there, as the rest of a sentence that starts with the line. */
  readonly seen: string;
  readonly fix: string;
}

const PRINTS: { readonly [K in LeftPointing["what"]]: (n: LeftPointing, by: string) => Pointless } = {
  contents: (n, by) => ({
    seen: `the table of contents lists ${n.count === n.of ? plural(n.count, "heading") : `${n.count} of its ${n.of} headings`} ${by} took out, and Word prints "Error! Bookmark not defined." in each`,
    fix: `delete its line, and each line after it that holds ⟦field TOC⟧${n.count === n.of ? "" : ", or tell the user to update the table in Word"}`,
  }),
  REF: (n, by) => ({
    seen: `${fieldsOn(n)} at what ${by} took out, and Word prints "Error! Reference source not found." there`,
    fix: INSTEAD,
  }),
  PAGEREF: (n, by) => ({
    seen: `${fieldsOn(n)} at what ${by} took out, and Word prints "Error! Bookmark not defined." there`,
    fix: INSTEAD,
  }),
  NOTEREF: (n, by) => ({
    seen: `${fieldsOn(n)} at a note ${by} took out, and Word prints an error there`,
    fix: INSTEAD,
  }),
  link: (n, by) => ({
    seen: `its ${n.count === 1 ? "link" : "links"} to ${(n.to ?? []).join(" and ")} ${n.count === 1 ? "leads" : "lead"} nowhere, as ${by} took out what ${n.to?.length === 1 ? "it names" : "they name"}`,
    fix: "write the #name of another place in the ( ), or the words alone",
  }),
  section: () => ({
    seen: "its section break leaves a section with nothing in it, which Word prints as a blank page",
    fix: "delete its line",
  }),
  page: () => ({
    seen: "its ⟦page break⟧ starts a page with nothing on it, which Word prints blank",
    fix: "delete the page break",
  }),
};

/** `by`: who took out what it pointed at, "this save" in its own receipt. */
export const pointless = (n: LeftPointing, by: string): Pointless => PRINTS[n.what](n, by);

export const leftPointingIn = (notes: readonly FolderNote[]): LeftPointing[] =>
  notes.flatMap((n) => (n.note === "left_pointing" ? [n] : []));

const lineRef = (at: LineAt): string => `${at.file} line ${at.line}`;

/** The receipt's lines on them, each where it is now and what to write to clear it. */
export function pointingLines(notes: readonly FolderNote[], lineOf: LineOfAnchor): string[] {
  const left = leftPointingIn(notes);
  if (left.length === 0) return [];
  return [
    "Left pointing at nothing by this save:",
    ...left.map((n) => {
      const { seen, fix } = pointless(n, "this save");
      return `- ${lineRef(lineOf(n.anchor) ?? n.at)}: ${seen}: ${fix}.`;
    }),
  ];
}

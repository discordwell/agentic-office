// One sequence's section lines in a save: each ⟦section break⟧ line's [ ] and the body's last line against the base's,
// and a new break line where walk.ts makes its run's insert.
import type { FolderSwitches } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp, NewBlock } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import { lineText } from "./line.ts";
import { problem, readOnly } from "./problems.ts";
import { endOfBase, isSectionLine, newSection, setupChange, type Fixed } from "./sections.ts";
import type { Entry, Seq } from "./seq.ts";

export { isSectionLine } from "./sections.ts";

const CLOSED = readOnly(
  "A save cannot change a section's page setup here; keep the line as it was.",
);

function setup(
  line: Fixed,
  was: Fixed | undefined,
  anchor: AnchorId,
  sw: FolderSwitches,
  out: Collect,
): void {
  if (!sw.expressible.has("set_section")) {
    if ((line.meta ?? []).join("·") !== (was?.meta ?? []).join("·"))
      out.problems.push(
        problem(CLOSED, line.at, lineText(line), was === undefined ? null : lineText(was)),
      );
    return;
  }
  const o = setupChange(line, was, anchor);
  if (o.change !== null) out.change(out.key(line.at), o.change);
  if (o.problem !== null) out.problems.push(o.problem);
}

/** Each section's line against its base line: a changed [ ] is its section's set_section, or a refusal. */
export function sectionSetups(view: BaseView, seq: Seq, sw: FolderSwitches, out: Collect): void {
  for (const e of seq.entries) {
    const b = e.base;
    if (e.refused || b === null || b.block.kind !== "section_mark" || !isSectionLine(e.line))
      continue;
    setup(e.line, b.line.kind === "fixed" ? b.line : undefined, b.anchor, sw, out);
  }
  const end = seq.end === undefined ? null : endOfBase(view);
  if (seq.end !== undefined && end !== null) setup(seq.end, end.line, end.anchor, sw, out);
}

const real = (e: Entry | undefined): e is Entry => e !== undefined && !e.refused;

/** Why a new break at entry k leaves a section with nothing in it, which Word prints as a blank page; null: none. */
function emptySection(seq: Seq, k: number): string | null {
  let above: Entry | undefined;
  for (let j = k - 1; j >= 0 && above === undefined; j--)
    if (real(seq.entries[j])) above = seq.entries[j];
  if (above === undefined)
    return "A section break ends the lines above it, and no line is above it.";
  if (isSectionLine(above.line))
    return "A section break right after another leaves a section with nothing in it, which Word prints as a blank page.";
  const below = seq.entries.slice(k + 1).some((e) => real(e) && !isSectionLine(e.line));
  return below
    ? null
    : "A section break needs lines after it: the body's last section is what follows it.";
}

/**
 * A new section break line as its block, and the set_section its new mark (`self`, "@j") takes once the break is
 * made when its words ask for its own header or footer; null when it is refused (its problem told).
 */
export function newBreak(
  seq: Seq,
  k: number,
  line: Fixed,
  sw: FolderSwitches,
  out: Collect,
  self: AnchorId,
): { readonly block: NewBlock; readonly formats: readonly DocOp[] } | null {
  const made = newSection(line, sw);
  const empty = "refused" in made ? null : emptySection(seq, k);
  const refused = "refused" in made ? made.refused : empty === null ? null : readOnly(empty);
  if (refused === null && "block" in made) {
    const own =
      made.own === undefined ? [] : [{ op: "set_section" as const, anchor: self, own: made.own }];
    return { block: made.block, formats: own };
  }
  if (refused !== null) out.problems.push(problem(refused, line.at, lineText(line), null));
  return null;
}

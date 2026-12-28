// One sequence's section lines in a save: each ⟦section break⟧ line's [ ] and the body's last line against the base's,
// and a new break line where walk.ts makes its run's insert.
import type { FolderChange, FolderSwitches, LineAt } from "@agentic-office/contracts/folder";
import type {
  AnchorId,
  DocOp,
  NewBlock,
  PageLayout,
  SectionStart,
  SetSection,
} from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import { lineText } from "./line.ts";
import { problem, readOnly } from "./problems.ts";
import { emptySection, END, type Links, type SectionPlan } from "./section-plan.ts";
import { endOfBase, isSectionLine, newSection, setupChange, startOf, type Fixed } from "./sections.ts";
import { isOwn, type Seq } from "./seq.ts";

export { isSectionLine } from "./sections.ts";

const CLOSED = readOnly(
  "A save cannot change a section's page setup here; keep the line as it was.",
);

/** The end line's set_section on a new block of the last part, which walk.ts gives the insert that makes it. */
export interface LastSetup {
  /** The new line's entry: the first new block from it on takes the set_section. */
  readonly entry: number;
  /** The end line, where the receipt names it. */
  readonly at: LineAt;
  /** The set_section with no anchor yet: the insert gives it "@" and its block's index. */
  readonly op: Omit<SetSection, "anchor">;
}

/** A section line's [ ] against its base line's, as its section's set_section, or a refusal; null when it asks none. */
function setup(
  line: Fixed,
  was: Fixed | undefined,
  anchor: AnchorId,
  sw: FolderSwitches,
  out: Collect,
  links?: Links,
): FolderChange | null {
  if (!sw.expressible.has("set_section")) {
    if ((line.meta ?? []).join("·") !== (was?.meta ?? []).join("·"))
      out.problems.push(
        problem(CLOSED, line.at, lineText(line), was === undefined ? null : lineText(was)),
      );
    return null;
  }
  const o = setupChange(line, was, anchor, links);
  if (o.problem !== null) out.problems.push(o.problem);
  return o.change;
}

/** The words of a kept break's line that ask another start of the section after it. */
interface NextStart {
  readonly anchor: AnchorId;
  readonly at: LineAt;
  readonly start: SectionStart;
}

/**
 * Each kept break's line whose words ask another start of the section after it, by the entry of the line where that
 * section ends (END: the document's last line). Refused where the save also puts a break into that section or takes its
 * own out, as the section that starts there is then another.
 */
function nextStarts(view: BaseView, seq: Seq, sw: FolderSwitches, out: Collect): Map<number, NextStart> {
  const starts = new Map<number, NextStart>();
  if (!sw.expressible.has("set_section") || !seq.entries.some((e) => !isOwn(e) && isSectionLine(e.line))) return starts;
  const marks = (view.groups.get("body") ?? []).filter((b) => b.block.kind === "section_mark");
  const lines = seq.entries.flatMap((e, k) => (!e.refused && isSectionLine(e.line) ? [{ e, k }] : []));
  lines.forEach(({ e }, i) => {
    const was = e.base?.line.kind === "fixed" ? startOf(e.base.line.raw) : null;
    const now = startOf(isSectionLine(e.line) ? e.line.raw : "");
    if (e.base === null || was === null || "refused" in was || "refused" in now) return;
    if (was.start === now.start) return;
    const next = lines[i + 1];
    const mark = marks[marks.indexOf(e.base) + 1];
    if (next === undefined ? mark === undefined : next.e.base !== null && next.e.base === mark)
      starts.set(next?.k ?? END, { anchor: e.base.anchor, at: e.line.at, start: now.start });
    else
      out.problems.push(problem(readOnly(SPLIT), e.line.at, lineText(e.line), lineText(e.base.line)));
  });
  return starts;
}
const SPLIT =
  "The section after this break is another once this save's own breaks are made or taken out, so how it starts is a save of its own: keep this line as it was, save, then write how the section after it starts.";

/** The change of the section line at `k` with the start its section is asked, which it takes from `starts`. */
function started(c: FolderChange | null, starts: Map<number, NextStart>, k: number): FolderChange | null {
  const next = starts.get(k);
  const op = c?.c === "format" ? c.ops[0] : undefined;
  if (c?.c !== "format" || next === undefined || op?.op !== "set_section") return c;
  starts.delete(k);
  return { ...c, ops: [{ ...op, start: next.start }] };
}

const startAlone = ({ anchor, at, start }: NextStart): FolderChange => ({
  c: "format",
  anchor,
  at,
  ops: [{ op: "set_section", anchor, after: true, start }],
});

/**
 * Each section's line against its base line: a changed [ ] is its section's set_section, or a refusal. The end
 * line's goes on a kept block of the last part; on a new one, it is returned for the insert that makes it.
 */
export function sectionSetups(
  view: BaseView,
  seq: Seq,
  sw: FolderSwitches,
  plan: SectionPlan,
  out: Collect,
): LastSetup | null {
  const starts = nextStarts(view, seq, sw, out);
  seq.entries.forEach((e, k) => {
    const b = e.base;
    if (e.refused || b === null || b.block.kind !== "section_mark" || !isSectionLine(e.line))
      return;
    if (isOwn(e) && !plan.links.has(k)) return;
    const was = b.line.kind === "fixed" ? b.line : undefined;
    const c = started(setup(e.line, was, b.anchor, sw, out, plan.links.get(k)), starts, k);
    if (c !== null) out.change(out.key(e.line.at), c);
  });
  const end = endOfBase(view);
  if (seq.group === "body" && seq.end === undefined && end !== null)
    out.notes.push({ note: "end_kept", at: end.line.at });
  // A start no section line's own change took is told on its break's line.
  const alone = (): void => {
    for (const s of starts.values()) out.change(out.key(s.at), startAlone(s));
  };
  if (seq.end === undefined || end === null) {
    alone();
    return null;
  }
  const last = plan.last ?? { anchor: end.anchor };
  // A new block has no anchor yet: the insert that makes it takes the set_section (walk.ts).
  const anchor = "anchor" in last ? last.anchor : end.anchor;
  const c = started(setup(seq.end, end.line, anchor, sw, out, plan.links.get(END)), starts, END);
  alone();
  if (c?.c !== "format") return null;
  const op = c.ops[0];
  if (op?.op !== "set_section") return null;
  if ("anchor" in last) {
    const ops = "after" in last ? [{ ...op, after: true as const }] : [op];
    out.change(out.key(seq.end.at), { ...c, ops });
    return null;
  }
  const { anchor: _none, ...rest } = op;
  return { entry: last.entry, at: seq.end.at, op: rest };
}

/**
 * The page the save gives the section that a new table before entry `from` goes into, by the changed [ ] of the line
 * that ends the section, as a NewBlock's `page`; none where a new break ends it, whose own insert says its page.
 */
export function pageGiven(
  view: BaseView,
  seq: Seq,
  from: number,
): { readonly page?: PageLayout } {
  if (seq.group !== "body") return {};
  const next = seq.entries.slice(from).find((e) => !e.refused && isSectionLine(e.line));
  const [line, was] =
    next === undefined ? [seq.end, endOfBase(view)] : [next.line, next.base];
  if (line?.kind !== "fixed" || was?.line.kind !== "fixed") return {};
  const change = setupChange(line, was.line, was.anchor).change;
  const op = change?.c === "format" ? change.ops[0] : undefined;
  if (op?.op !== "set_section") return {};
  const { orientation, paper, margins, columns } = op;
  const page = {
    ...(orientation === undefined ? {} : { orientation }),
    ...(paper === undefined ? {} : { paper }),
    ...(margins === undefined ? {} : { margins }),
    ...(columns === undefined ? {} : { columns }),
  };
  return Object.keys(page).length === 0 ? {} : { page };
}

/**
 * The end line's set_section for an insert, on the first block it makes from the set_section's entry on, by "@" and
 * that block's index (`made`: each made line's block, by its entry), with the end line for the receipt; null when it
 * makes none there.
 */
export function endsIn(
  last: LastSetup | null,
  made: ReadonlyMap<number, number>,
): { readonly ops: readonly DocOp[]; readonly at: LineAt } | null {
  if (last === null) return null;
  const k = [...made.keys()].filter((x) => x >= last.entry).sort((a, b) => a - b)[0];
  const j = k === undefined ? undefined : made.get(k);
  return j === undefined
    ? null
    : { ops: [{ ...last.op, anchor: `@${j}` as AnchorId }], at: last.at };
}

/**
 * A new section break line as its block, and the set_section its new mark (`self`, "@j") takes once the break is
 * made when its words ask for its own header or footer, or for the one before's; null when it is refused (its
 * problem told).
 */
export function newBreak(
  seq: Seq,
  k: number,
  line: Fixed,
  sw: FolderSwitches,
  out: Collect,
  self: AnchorId,
  links: Links,
): { readonly block: NewBlock; readonly formats: readonly DocOp[] } | null {
  const made = newSection(line, sw, links);
  const empty = "refused" in made ? null : emptySection(seq, k);
  const refused = "refused" in made ? made.refused : empty === null ? null : readOnly(empty);
  if (refused === null && "block" in made) {
    const none = Object.keys(made.links).length === 0;
    return {
      block: made.block,
      formats: none ? [] : [{ op: "set_section" as const, anchor: self, ...made.links }],
    };
  }
  if (refused !== null) out.problems.push(problem(refused, line.at, lineText(line), null));
  return null;
}

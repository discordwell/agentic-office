// A format op's lines in a write result (doc.format): the block's style, list and runs before and after, read from the
// receipt's format units. The text is not repeated: a format leaves it as it was.
import type {
  AskedChange,
  ChangedUnit,
  FormatFacts,
  FormattedRun,
  FormatWhat,
} from "../receipt.ts";
import { paraText } from "../para-facts.ts";
import { drop, keep, type Line } from "./text.ts";

/** The format ops' kinds, which the write result renders from their units. */
export const FORMAT_OPS: ReadonlySet<AskedChange["kind"]> = new Set([
  "set_style",
  "set_list",
  "format_runs",
  "set_paragraph",
]);

function listText(list: FormatFacts["list"]): string {
  if (list === null) return "not in a list";
  const label = list.label === null ? "label not computed" : `"${list.label}"`;
  return `list ${list.listId} · level ${list.level} · label ${label}`;
}

function runText(r: FormattedRun): string {
  const marks = r.marks.length === 0 ? "plain" : r.marks.join(",");
  const style = r.characterStyle === null ? "" : ` [${r.characterStyle}]`;
  return `"${r.text}" ${marks}${style}`;
}

const WHAT: Readonly<Record<string, FormatWhat>> = {
  set_style: "style",
  set_list: "list",
  format_runs: "run",
  set_paragraph: "paragraph",
};

/** What changed in one formatted block, before → after: all of it, or what `only` names. */
export function formatUnitLines(
  u: Extract<ChangedUnit, { change: "format" }>,
  only?: FormatWhat,
): Line[] {
  const out: Line[] = [];
  const shows = (w: FormatWhat): boolean =>
    u.what.includes(w) && (only === undefined || only === w);
  if (shows("style")) out.push(keep(`  style: ${u.before.style} → ${u.after.style}`));
  if (shows("list"))
    out.push(keep(`  list: ${listText(u.before.list)} → ${listText(u.after.list)}`));
  const was = u.before.paragraph;
  const now = u.after.paragraph;
  if (shows("paragraph") && was !== undefined && now !== undefined) {
    out.push(drop(`  paragraph before: ${paraText(was)}`, 3));
    out.push(keep(`  paragraph now: ${paraText(now)}`));
  }
  if (shows("run")) {
    out.push(drop(`  runs before: ${u.before.runs.map(runText).join(" ")}`, 3));
    out.push(keep(`  runs now: ${u.after.runs.map(runText).join(" ")}`));
  }
  return out;
}

/** A format op's evidence: each block it names, as its format unit says. */
export function formatLines(a: AskedChange, changed: readonly ChangedUnit[]): Line[] {
  return a.anchors.flatMap((anchor) => {
    const u = changed.find((x) => x.change === "format" && x.anchor === anchor);
    return u?.change === "format" ? formatUnitLines(u, WHAT[a.kind]) : [];
  });
}

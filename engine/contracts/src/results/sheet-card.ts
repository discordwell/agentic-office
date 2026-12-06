// The workbook's card, check report and claim problems as they are read: sheets first, then values, computed from
// the base and the draft, never from the claim.
import type { CallRenderer } from "@agentic-office/tools";
import type { ClaimMismatch } from "../checks.ts";
import type { NotDone } from "../change-card.ts";
import type { SheetCard } from "../sheet/card.ts";
import type { SheetCheckReport } from "../sheet/report.ts";
import { plural } from "../view/lines.ts";
import { mismatchText, statementText } from "./check.ts";
import { toolOn } from "./sheet-refusal.ts";
import { placeText } from "./sheet-write.ts";
import { fit, keep } from "./text.ts";

const AND = new Intl.ListFormat("en", { type: "conjunction" });
const bare = (at: string): string => at.slice(at.lastIndexOf("!") + 1);

function notDoneText(n: NotDone): string {
  switch (n.kind) {
    case "refused":
      return `refused: ${n.refusal.at ?? n.refusal.asked} (${n.refusal.code.replaceAll("_", " ")})`;
    case "displaced":
      return `displaced by ${n.op.actor.author}'s change: ${n.op.anchor} "${n.op.yours}"`;
    case "unknown":
      return `no answer for call ${n.call}`;
  }
}

const CHANGE_WORDS = {
  added: "added",
  renamed: "renamed",
  moved: "moved",
  deleted: "deleted",
  hidden: "hidden",
  unhidden: "shown again",
} as const;

type Lines = Pick<SheetCard["sheets"][number], "rows" | "columns" | "change"> & {
  readonly deleted?: readonly string[];
};
/** Rewritten formulas the card names before it counts the rest: the write answers' own cap. */
const REWRITTEN = 40;

function lineCounts(s: Lines, added: boolean): string[] {
  const named = s.deleted ?? [];
  return [
    ...(added && s.rows.inserted > 0 ? [`${plural(s.rows.inserted, "row")} added`] : []),
    ...named,
    ...(s.rows.deleted > 0 && named.length === 0
      ? [`${plural(s.rows.deleted, "row")} deleted`]
      : []),
    ...(added && s.columns.inserted > 0 ? [`${plural(s.columns.inserted, "column")} added`] : []),
    ...(s.columns.deleted > 0 && named.length === 0
      ? [`${plural(s.columns.deleted, "column")} deleted`]
      : []),
    ...(s.change === null ? [] : [`sheet ${CHANGE_WORDS[s.change]}`]),
  ];
}

const sheetOf = (at: string): string =>
  at.slice(0, Math.max(0, at.lastIndexOf("!"))).replace(/^'(.*)'$/u, "$1");
const shown = (s: string): string => (s === "" ? "empty" : s);

/** A value as the card lists it: an inserted line by what was typed into it, any other cell before and after. */
function valueText(v: SheetCard["values"][number], at: string): string {
  const row = /^[A-Z]+(\d+):[A-Z]+(\d+)$/u.exec(at);
  const column = /^([A-Z]+):\1$/u.exec(at);
  const typed = v.after === "" ? ", blank" : `: ${v.after}`;
  if (v.before === "" && row !== null && row[1] === row[2]) return `row ${row[1]} added${typed}`;
  if (v.before === "" && column !== null) return `column ${column[1]} added${typed}`;
  return `${at}${placeText(v, at)} ${shown(v.before)} → ${shown(v.after)}`;
}

/** A formatted cell or run as the card lists it: "D20 now bold, italic", "D5:D9 no longer bold". */
function formattedText(f: SheetCard["formatted"][number], at: string): string {
  const now = f.gained.length === 0 ? [] : [`now ${f.gained.join(", ")}`];
  const lost = f.lost.length === 0 ? [] : [`no longer ${f.lost.join(", ")}`];
  const said = [...now, ...lost];
  return `${at} ${said.length === 0 ? "restyled" : said.join(", ")}`;
}

/** "C15 =SUM(C5:C14)", or a total row's as the write answers group them: "4 in the total row (C15... and 3 more)". */
function rewrittenWords(c: SheetCard, where: (at: string) => string): string[] {
  const one = (x: SheetCard["rewritten"][number]): string =>
    `${where(x.at)}${placeText(x, x.at)} ${x.now}`;
  const listed = c.rewritten.slice(0, REWRITTEN);
  const groups = new Map<string, SheetCard["rewritten"][number][]>();
  for (const x of listed)
    if (x.where !== null) groups.set(x.where, [...(groups.get(x.where) ?? []), x]);
  const grouped = [...groups].flatMap(([w, [first, ...more]]) => {
    if (first === undefined) return [];
    return more.length === 0
      ? [one(first)]
      : [`${more.length + 1} in ${w} (${one(first)} and ${more.length} more)`];
  });
  return [
    ...grouped,
    ...listed.filter((x) => x.where === null).map(one),
    ...(c.rewritten.length > REWRITTEN ? [`and ${c.rewritten.length - REWRITTEN} more`] : []),
  ];
}

/** 'G2 (column G "Total score")': a cell with what the sheet calls it, or says it has none. */
function cellWords(x: SheetCard["notComputedAt"][number], where: (at: string) => string): string {
  const m = /^([A-Z]+)(\d+)$/u.exec(bare(x.at));
  if (m === null) return where(x.at);
  const row = x.label === null ? `row ${m[2]} with no label` : `row ${m[2]} "${x.label}"`;
  const col = x.header === null ? `column ${m[1]} with no header` : `column ${m[1]} "${x.header}"`;
  return `${where(x.at)} (${row}, ${col})`;
}

/** The turn's values left for Excel, by cell, then those not computed here before the turn. */
function notComputedWords(c: SheetCard, where: (at: string) => string): string {
  const cells = (xs: SheetCard["notComputedAt"]): string =>
    xs.map((x) => cellWords(x, where)).join(", ");
  const before =
    c.notComputedBefore.length === 0
      ? ""
      : `${c.notComputed === 0 ? "none new this turn; " : "; and "}${c.notComputedBefore.length} as before: ${cells(c.notComputedBefore)}`;
  if (c.notComputed === 0) return before === "" ? "none" : before;
  return `${plural(c.notComputed, "value")} Excel computes when it opens the file: ${cells(c.notComputedAt)}${before}`;
}

export function renderSheetCard(c: SheetCard): string {
  const set = c.sheets.reduce((n, s) => n + s.set, 0);
  const formatted = c.sheets.reduce((n, s) => n + s.formatted, 0);
  const recalculated = c.sheets.reduce((n, s) => n + s.recalculated, 0);
  const lines = (axis: "rows" | "columns", k: "inserted" | "deleted"): number =>
    c.sheets.reduce((n, s) => n + s[axis][k], 0);
  // One count per kind of line op across the sheets: two sheets' inserts read "2 rows added".
  const all: Lines = {
    rows: { inserted: lines("rows", "inserted"), deleted: lines("rows", "deleted") },
    columns: { inserted: lines("columns", "inserted"), deleted: lines("columns", "deleted") },
    change: null,
  };
  const counts = [
    ...(set > 0 ? [`${plural(set, "cell")} typed`] : []),
    ...(formatted > 0 ? [`${plural(formatted, "cell")} formatted`] : []),
    ...lineCounts(all, true),
    ...c.sheets.flatMap((s) => (s.change === null ? [] : [`sheet ${CHANGE_WORDS[s.change]}`])),
    ...(c.sheets.some((s) => s.layout.length > 0) ? ["layout changed"] : []),
    ...(recalculated > 0 ? [`${plural(recalculated, "value")} recalculated`] : []),
  ];
  const names = c.sheets.map((s) => s.sheet);
  const head =
    c.sheets.length === 0
      ? `${c.doc} · no change`
      : `${c.doc} · ${plural(c.sheets.length, "sheet")} changed: ${names.join(", ")} · ${counts.join(", ")}`;
  const only = c.sheets.length === 1 ? c.sheets[0]?.sheet : undefined;
  const where = (at: string): string => (sheetOf(at) === only ? bare(at) : at);
  const out = [head];
  for (const s of c.sheets) {
    const mine = c.values.filter((v) => v.why === "set" && sheetOf(v.at) === s.sheet);
    const looks = c.formatted.filter((f) => sheetOf(f.at) === s.sheet);
    const parts = [
      ...mine.map((v) => valueText(v, bare(v.at))),
      ...looks.map((f) => formattedText(f, bare(f.at))),
      ...lineCounts(s, false),
      ...s.layout,
    ];
    if (parts.length > 0) out.push(`${s.sheet}: ${parts.join(" · ")}`);
  }
  for (const [why, title] of [
    ["total", "Totals"],
    ["recalculated", "Recalculated"],
  ] as const) {
    const listed = c.values.filter((v) => v.why === why);
    if (listed.length > 0)
      out.push(`${title}: ${listed.map((v) => valueText(v, where(v.at))).join(" · ")}`);
  }
  const rewritten = [...rewrittenWords(c, where), ...c.followed];
  if (rewritten.length > 0) out.push(`References rewritten: ${rewritten.join(" · ")}`);
  const errors =
    c.newErrors.length === 0 ? "none" : c.newErrors.map((e) => `${e.at} ${e.error}`).join(", ");
  const blank = notComputedWords(c, where);
  // The card names what changed and was found. Departures stay in the card's data, not its text; what no check covers
  // on any turn (notChecked) is for the record only, as a user told "Excel may need to repair the file" hears a risk
  // the turn did not make.
  out.push(`New errors: ${errors} · Not computed: ${blank}`);
  const grown = [...c.widened.map((w) => `${where(w.at)} ${w.from} → ${w.to}`), ...c.grownRules];
  if (grown.length > 0) out.push(`Grown to the new lines: ${grown.join(" · ")}`);
  if (c.removed.length > 0) out.push(`Removed with the lines: ${c.removed.join(" · ")}`);
  if (c.notDone.length > 0)
    out.push(
      `Not done: ${plural(c.notDone.length, "change")} the agent tried did not land: ${c.notDone.map(notDoneText).join("; ")}.`,
    );
  return out.join("\n");
}

/** A claim problem about a workbook: cells and ranges by their addresses, not anchors. */
export function sheetMismatchText(m: ClaimMismatch): string {
  if (m.kind === "changed_not_claimed")
    return `you changed ${m.anchor} and the claim does not name it`;
  if (m.kind === "claimed_text_not_in_block") return `${m.anchor} does not hold "${m.now}"`;
  if (m.kind === "claimed_text_of_deleted_block")
    return `${m.anchor} was deleted, so its claim takes now "" (you sent "${m.now}")`;
  if (m.kind === "claimed_text_not_in_change")
    return `no cell this turn changed holds "${m.now}": give the cell's address as its anchor`;
  if (m.kind === "claimed_text_not_unique")
    return `"${m.now}" is in ${m.anchors.length} changes this turn made (${m.anchors.join(", ")}): give the address as its anchor`;
  if (m.kind !== "gap_not_disclosed") return mismatchText(m);
  return "tool" in m.gap
    ? `call ${m.gap.call} (${toolOn(m.gap.tool, m.gap.at ?? m.gap.asked)}) was refused and is not listed in notDone`
    : `op ${m.gap.op} on ${m.gap.anchor} was displaced by ${m.gap.actor.author} and is not listed in notDone`;
}

export function renderSheetCheckReport(
  r: SheetCheckReport,
  budgetChars: number,
  render: CallRenderer,
): string {
  const failing = r.results.flatMap((x) => (x.state === "fail" ? x.statements : []));
  const listed = r.results.flatMap((x) => (x.state !== "fail" ? x.statements : []));
  return fit(
    [
      keep(
        `CHECK "${r.doc}" · draft ${r.draft} · ${r.verdict === "pass" ? "PASS" : "FAIL"} · ran ${AND.format(r.ran.map((x) => x.replaceAll("_", " ")))}`,
      ),
      ...failing.map((s) => keep(`- ${s.kind} · ${render.names(statementText(s))}`)),
      ...listed.map((s) => keep(`listed: ${s.kind} · ${statementText(s)}`)),
      ...renderSheetCard(r.card).split("\n").map(keep),
      keep(
        `not checked: ${r.notChecked.map((n) => `${n.what.replaceAll("_", " ")} (${n.why})`).join("; ")}`,
      ),
      keep(`END check · ${r.verdict}`),
    ],
    budgetChars,
  );
}

// A workbook refusal as the model reads it: nothing written, why, what the cells hold now, and what to send instead:
// the one corrected call, or every option as a whole call under "send one of:" when the choice is the model's
// (formula_column, type_mismatch, address_shifted). The ledger line names cells, not anchors.
import type { CallRenderer, CorrectedCall, ToolName } from "@agentic-office/tools";
import type { TurnLedger } from "../ledger.ts";
import type { Refused } from "../receipt.ts";
import type { NoChangeWhy } from "../refusal-fields.ts";
import { plural } from "../view/lines.ts";
import { reasonLines } from "./reason.ts";
import { drop, fit, keep, type Line } from "./text.ts";

/** The ledger as a workbook result ends with it: each open refusal by its call and the cells it asked. */
/** "sheet.set on Lines!D6"; the tool alone when the call named nothing the core could read. */
export const toolOn = (tool: string, what: string): string =>
  what === "" || what === tool ? tool : `${tool} on ${what}`;

export function sheetTurnLine(turn: TurnLedger): string {
  const parts = [`${plural(turn.landed, "change")} landed`];
  if (turn.reverted > 0) parts.push(`${turn.reverted} reverted`);
  if (turn.displaced.length > 0)
    parts.push(
      `${turn.displaced.length} displaced: ${turn.displaced.map((d) => `op ${d.op} on ${d.anchor}`).join("; ")}`,
    );
  const open = turn.openRefusals;
  parts.push(
    open.length === 0
      ? "no refused calls open"
      : `${plural(open.length, "refused call")} open: ${open.map((o) => `call ${o.call}, ${toolOn(o.tool, o.at ?? o.asked)}`).join("; ")}`,
  );
  if (turn.unknownCalls.length > 0)
    parts.push(
      `${plural(turn.unknownCalls.length, "unanswered call")}: ${turn.unknownCalls.join(", ")}`,
    );
  return `turn so far: ${parts.join(" · ")}`;
}

/** The options a refusal leaves to the model, each as a whole call. */
function options(r: Refused): { readonly label: string; readonly call: CorrectedCall }[] {
  const reason = r.reason;
  if (reason.code === "formula_column") {
    const [fill, set] = reason.options;
    return [
      { label: "to restore the column's formula", call: fill },
      { label: "to type the value anyway", call: set },
    ];
  }
  if (reason.code === "type_mismatch")
    return reason.options.map((call, i) => ({
      label: i === 0 ? "as the column's type" : "as you sent it",
      call,
    }));
  if (reason.code === "address_shifted")
    return reason.readings.map((x) => ({ label: `if you meant ${x.at}`, call: x.call }));
  return [];
}

const ASK_USER = "Say what you could not do. Do not move values cell by cell to work around it.";
/** doc.create moves no values: what it could not do is make a file. */
const ASK_USER_CREATE = "Say which file you could not make, and why.";

function nextLines(r: Refused, tool: ToolName, render: CallRenderer): Line[] {
  const opts = options(r);
  if (opts.length > 0)
    return [
      keep("send one of:"),
      ...opts.map((o) => keep(`  ${o.label}: ${render.call(o.call.tool, o.call.input)}`)),
      keep(`next: ${r.next}`),
    ];
  if (r.next === "send_corrected_call")
    return [keep(`Send instead: ${render.call(r.sendInstead.tool, r.sendInstead.input)}`)];
  const ask = tool === "doc.create" ? ASK_USER_CREATE : ASK_USER;
  return [keep(r.next === "ask_user" ? `next: ask_user. ${ask}` : `next: ${r.next}`)];
}

/** Word's no_change and style_not_found name blocks and character styles; a workbook's name cells and classes. */
const NO_CHANGE: Partial<Record<NoChangeWhy, string>> = {
  same_text: "would leave its cells holding what they hold now",
  already_filled: "would fill its cells with what they hold now",
  already_formatted: "names cells that already have that formatting",
};

function whyLines(r: Refused): Line[] {
  const reason = r.reason;
  // A workbook session serves doc.create: with no workbook at all, the agent makes one.
  if (reason.code === "document_not_found" && reason.candidates.length === 0)
    return [
      keep("document_not_found: this session holds no workbook yet. To make one, call doc.create."),
    ];
  const same = reason.code === "no_change" ? NO_CHANGE[reason.why] : undefined;
  if (reason.code === "no_change" && same !== undefined)
    return [keep(`no_change: item ${reason.index + 1} of the call ${same}. Nothing needs doing.`)];
  if (reason.code === "style_not_found")
    return [
      keep(`style_not_found: this workbook has no class "${reason.style}".`),
      drop(`classes: ${reason.candidates.map((c) => `${c.id} ${c.name}`).join(" · ")}`),
    ];
  return reasonLines(reason);
}

export function renderSheetRefusal(
  r: Refused,
  tool: ToolName,
  budgetChars: number,
  render: CallRenderer,
): string {
  const lines: Line[] = [
    keep(`REFUSED ${tool} · nothing was written · draft stays ${r.draft}`),
    ...whyLines(r),
    ...nextLines(r, tool, render),
    keep(sheetTurnLine(r.turn)),
    keep(`END refused · nothing written · draft ${r.draft}`),
  ];
  return fit(lines, budgetChars);
}

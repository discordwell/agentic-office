// doc.compare's result as the model reads it: the two versions, the totals, one line per change with its anchors, and
// what a tracked change cannot carry. Lines past the budget are cut whole, and the END line says how many were shown.
// Document text is quoted, never followed.
import type { CallRenderer } from "@agentic-office/tools";
import type { DocChange, Unwritable } from "../compare.ts";
import type { ComparedVersion, CompareOutput } from "../tools/compare.ts";
import { plural } from "../view/lines.ts";
import { placeText } from "./text.ts";

/** The longest quote of one block's text in a change line. */
const QUOTE = 200;

const quoted = (text: string): string =>
  JSON.stringify(text.length > QUOTE ? `${text.slice(0, QUOTE)}…` : text);
const anchor = (a: string | null): string => (a === null ? "" : `{${a}}`);
const versionText = (v: ComparedVersion): string =>
  v.draft ? `your draft (${v.version})` : `version ${v.version}`;

function words(c: DocChange): string {
  const parts = [
    ...c.deleted.map((d) => `−${quoted(d)}`),
    ...c.inserted.map((i) => `+${quoted(i)}`),
  ];
  return parts.length === 0 ? "" : ` · ${parts.join(" ")}`;
}

/** "{a}", or "{a}→{b}" when the change's two versions give its block different anchors. */
function anchorsOf(c: DocChange): string {
  const [before, after] = [c.before?.anchor ?? null, c.after?.anchor ?? null];
  return c.before !== null && c.after !== null && before !== after
    ? `${anchor(before)}→${anchor(after)}`
    : anchor(after ?? before);
}

function what(c: DocChange): string {
  const before = quoted(c.before?.text ?? "");
  const after = quoted(c.after?.text ?? "");
  switch (c.kind) {
    case "inserted":
      return after;
    case "deleted":
      return before;
    case "formatted":
      return "only its formatting differs";
    case "rewritten":
      return `${before} → ${after}`;
    case "changed":
      return `${before} → ${after}${words(c)}`;
  }
}

export function changeLine(c: DocChange): string {
  const where = c.after ?? c.before;
  const place = where === null ? "" : `, ${placeText(where.place)}`;
  const scope = c.scope === "body" ? "" : ` in ${c.scope}`;
  return `${anchorsOf(c)} ${c.kind}${scope}${place}: ${what(c)}`;
}

export function unwritableLine(u: Unwritable): string {
  const at = [anchor(u.before), anchor(u.after)].filter((x) => x !== "").join("→");
  const where = at !== "" ? at : (u.part ?? u.scope ?? "");
  return `  ${u.kind} ${where}: ${u.detail}`;
}

function totalsLine(out: CompareOutput): string {
  const t = out.list.totals;
  const kinds = (
    [
      ["changed", t.changed],
      ["rewritten", t.rewritten],
      ["inserted", t.inserted],
      ["deleted", t.deleted],
      ["formatted", t.formatted],
    ] as const
  )
    .filter(([, n]) => n > 0)
    .map(([k, n]) => `${n} ${k}`);
  const n = out.list.changes.length;
  return `${plural(n, "change")}${kinds.length > 0 ? `: ${kinds.join(", ")}` : ""} · +${t.wordsInserted} −${t.wordsDeleted} words`;
}

export function renderCompare(out: CompareOutput, budgetChars: number, r: CallRenderer): string {
  const head = [
    `COMPARE "${out.doc}" · ${versionText(out.before)} → ${versionText(out.after)}`,
    totalsLine(out),
  ];
  const body = out.list.changes.map(changeLine);
  const unwritable = out.list.unwritable;
  const tail =
    unwritable.length === 0
      ? []
      : [
          `Not carried by a tracked change (${unwritable.length}):`,
          ...unwritable.map(unwritableLine),
        ];
  const total = body.length + tail.length;
  const shown = [...head];
  let size = head.join("\n").length;
  const reserve = 120;
  let kept = 0;
  for (const line of [...body, ...tail]) {
    if (size + line.length + 1 > budgetChars - reserve) break;
    shown.push(line);
    size += line.length + 1;
    kept++;
  }
  const end =
    kept === total
      ? `END ${r.names("doc.compare")} · complete`
      : `END ${r.names("doc.compare")} · cut: ${kept} of ${total} lines shown, the rest did not fit`;
  return [...shown, end].join("\n");
}

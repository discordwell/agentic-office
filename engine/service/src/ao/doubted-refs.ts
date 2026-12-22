// Clause numbers typed as words that the save left so, as it changed which clause has each (ReceiptNote ref_doubt): one
// line of the receipt for all, each number with the two clauses and the words that make it a live reference to either.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { LineOfAnchor } from "./held-lines.ts";
import { where } from "./taken.ts";

type Doubt = Extract<ReceiptNote, { note: "ref_doubt" }>;
/** The most numbers the line names. */
const MOST = 5;

const short = (s: string): string => {
  const line = s.replace(/⟦field REF[^⟦⟧]*: "([^"]*)"⟧/gu, "$1").replace(/\s+/gu, " ").trim();
  return line.length <= 50 ? line : `${line.slice(0, line.lastIndexOf(" ", 50))}…`;
};
const token = (number: string): string => `⟦field REF: "${number}"⟧`;

/** The clause that had the number, and what it is now. */
function before(n: Doubt, wasOf: LineOfAnchor): string {
  if (n.named !== null)
    return `"${short(n.named)}" before this save${n.number === null ? "" : `, which is ${n.number} now`}`;
  const old = wasOf(n.was);
  return `a clause this save took out${old === null ? "" : ` (${old.file}, was line ${old.line})`}`;
}

function said(all: readonly Doubt[], lineOf: LineOfAnchor, wasOf: LineOfAnchor): string {
  const n = all[0] as Doubt;
  const ats = all.flatMap((x) => lineOf(x.anchor) ?? []);
  const on = ats.length === 0 ? "" : ` on ${where(ats)}`;
  const now = n.now === null ? "no clause has it now" : `it is "${short(n.now)}" now`;
  const first = n.number === null ? null : token(n.number);
  const second = n.now === null ? null : token(n.shown);
  const write =
    first !== null && second !== null
      ? `write ${first} for the first, or ${second} for the second`
      : `write ${first ?? second ?? "the number of the clause you mean"} to lead there`;
  return `"${n.shown}"${on} was ${before(n, wasOf)}, and ${now} (${write})`;
}

export function doubtedRefs(
  notes: readonly ReceiptNote[],
  lineOf: LineOfAnchor,
  wasOf: LineOfAnchor,
): string[] {
  const by = Map.groupBy(
    notes.filter((n) => n.note === "ref_doubt"),
    (n) => `${n.was} ${n.shown}`,
  );
  if (by.size === 0) return [];
  const all = [...by.values()].map((x) => said(x, lineOf, wasOf));
  const more = all.length > MOST ? `; and ${all.length - MOST} more` : "";
  return [
    `- note: a number typed in new words stays plain words as this save changed which clause has it: ${all.slice(0, MOST).join("; ")}${more}. The ⟦field REF⟧ in the number's place is a live reference, and stays right when clauses move.`,
  ];
}

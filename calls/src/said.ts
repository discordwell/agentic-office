// What ao says of a line, as a sentence for a program: its words are written for an agent with the document's folder
// open, who has ↳ lines to write, a next save to make and a person to tell. A call has none of these.
import type { RefusalReason } from "@agentic-office/contracts";
import type { FolderProblem } from "@agentic-office/contracts/folder";
import { problemText } from "@agentic-office/service/ao";
import type { Laid } from "./layout.ts";

const IN_A_CALL: readonly (readonly [RegExp, string])[] = [
  [/ To keep its point, add it again on kept words, or say it in your reply\.?/gu, ""],
  [/,? (?:and|or) (?:tell the user|name it in notDone)\b[^:;.]*/gu, ""],
  [/ on its ↳ line/gu, ""],
  [/\bthis save\b/gu, "this call"],
  [/\bthe next save\b/gu, "a later call"],
  [/\b(a|A) save\b/gu, "$1 call"],
];

/** A sentence of ao's words. */
export function sentence(words: string): string {
  const said = IN_A_CALL.reduce((t, [from, to]) => t.replace(from, to), words);
  return `${said.charAt(0).toUpperCase()}${said.slice(1)}${/[.!?]$/u.test(said) ? "" : "."}`;
}

/** An edit that is refused for what ao would have made of it. `check`: what found it, for a report of the fault. */
export const faultSaid = (check: string | null): string =>
  `With this edit the file would not pass ao's own check of it${check === null ? "" : ` (${check})`}. That is a fault of ao and not of the edit, which was left out.`;

/** A typed number that would become an item's of the list beside it is the text's to mend, not a fault. */
const isFault = (r: RefusalReason): r is Extract<RefusalReason, { code: "core_fault" }> =>
  r.code === "core_fault" && !r.id.endsWith("joins the list");

/** Why the save refused an edit. `lines`: the lines of the file that the edit names, or that go with them. */
export function problemSaid(p: FolderProblem, lines: readonly Laid[]): string {
  const r = p.reason;
  if (r !== null && isFault(r)) return faultSaid(r.id);
  const pending = lines.flatMap((l) => l.pending.map((x) => x.id));
  if (r?.code !== "overlaps_foreign_revision" || pending.length === 0) return sentence(problemText(p) ?? p.said);
  const [change, it] = pending.length === 1 ? ["a tracked change", "it"] : ["tracked changes", "each of them"];
  return `The words hold ${change} that nobody has decided yet (${pending.join(", ")}): \`accept\` or \`reject\` ${it} in a call before this one, or leave the line as it is.`;
}

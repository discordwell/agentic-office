// The answers a Word form asks for in its content controls: which are given, and which still print the control's own
// prompt, "Click or tap here to enter text.", in whatever language it is.
import type { OpenDocument } from "@agentic-office/contracts";
import { child, controlProps, viewOf, wVal, type ControlKind, type Named } from "../../core/index.ts";
import { over, spaced, tokensOf, wordsAt } from "./word-tokens.ts";

const ASKS: ReadonlySet<ControlKind> = new Set(["rich_text", "plain_text", "combo_box", "drop_down", "date"]);

export interface Answer {
  /** What tells the control from the others of its file: its id, or its tag or name. */
  readonly key: string;
  /** What it shows, its prompt or its answer. */
  readonly shows: string;
  /** What asks for it: the words before it in its line, its cell or the cell before, or its own name. */
  readonly asked: string;
  readonly open: boolean;
}

/** The words inside token `at`, those of its paragraphs with a space between. */
const all = (n: Named, at: number): string => spaced([wordsAt(n, at), ...tokensOf(n, "w:p", at).map((p) => wordsAt(n, p))].join(" "));

/** The words of the cell before the one that holds token `at`, "" for none. */
function cellBefore(n: Named, at: number): string {
  const [cell, row] = [over(n, at, "w:tc"), over(n, at, "w:tr")];
  const before = row < 0 ? undefined : tokensOf(n, "w:tc", row).findLast((c) => c < cell && over(n, c, "w:tr") === row);
  return before === undefined ? "" : all(n, before);
}

function answerAt(n: Named, at: number): Answer | null {
  const props = controlProps(n, at);
  if (!ASKS.has(props.kind) || props.content < 0 || tokensOf(n, "w:sdt", at).length > 0) return null;
  const shows = all(n, props.content);
  if (shows === "") return null;
  const line = over(n, at, "w:p");
  const before = line < 0 ? "" : (wordsAt(n, line).split(shows)[0] ?? "").trim();
  const asked = [before, cellBefore(n, at), props.title ?? ""].find((w) => /\p{L}/u.test(w) && w !== shows) ?? "";
  const id = child(n, props.pr, "w:id");
  return { key: (id < 0 ? null : wVal(n, id)) ?? props.tag ?? props.title ?? "", shows, asked, open: props.placeholder };
}

/** The answers the file asks for, in its text, headers and footers, in reading order. */
export function answersIn(doc: OpenDocument): Answer[] {
  return viewOf(doc).wdoc.stories.flatMap(({ named: n, scope }) => (scope === "cmt" ? [] : tokensOf(n, "w:sdt").flatMap((at) => answerAt(n, at) ?? [])));
}
